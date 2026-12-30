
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

def _encrypt_draft_data(data_dict, password):
    data_to_encrypt = dict(data_dict)
    data_to_encrypt['_checksum'] = 'AIM_DECRYPT_VERIFIED'
    json_bytes = json.dumps(data_to_encrypt).encode('utf-8')
    salt = os.urandom(16)
    key = hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'), salt, 10000, 32)
    keystream = bytearray()
    counter = 0
    while len(keystream) < len(json_bytes):
        h = hashlib.sha256(key + counter.to_bytes(4, 'big')).digest()
        keystream.extend(h)
        counter += 1
    encrypted_bytes = bytes([b ^ k for b, k in zip(json_bytes, keystream)])
    return {
        'encrypted': True,
        'salt': base64.b64encode(salt).decode('utf-8'),
        'ciphertext': base64.b64encode(encrypted_bytes).decode('utf-8')
    }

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
        home_meds_list = live_reconciliation.get("home_meds_list", home_meds_list)
        continued_home_meds = live_reconciliation.get("continued_home_meds", continued_home_meds)
        withheld_home_meds = live_reconciliation.get("withheld_home_meds", withheld_home_meds)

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
        ("Plavix (Clopidogrel)", "chk_m_plavix", "75 mg OD (Fixed)"),
        ("Brilinta (Ticagrelor)", "chk_m_brilinta", f"{ss.get('sel_bril_d', '90 mg BD')}"),
        ("Pantoprazole", "chk_m_panto", "40mg OD (Fixed)"),
        ("Calcium Carbonate (CaCO3)", "chk_m_caco3", f"{ss.get('sel_caco_dose', '1 g')} {ss.get('sel_caco_freq', 'BD')}"),
        ("Rocaltriol / Calcitriol", "chk_m_rocal", f"{ss.get('sel_rocal_dose', '0.25 mcg')} {ss.get('sel_rocal_freq', 'OD')}"),
        ("Dapagliflozin / Empagliflozin", "chk_m_sglt2", f"{ss.get('sel_sglt2_choice', 'Dapagliflozin 10mg OD')}"),
        ("Spironolactone", "chk_m_spiro", f"{ss.get('sel_spiro_dose', '25 mg')} {ss.get('sel_spiro_freq', 'OD')}"),
        ("Frusemide", "chk_m_fruse", f"{ss.get('sel_fruse_dose', '40 mg')} {ss.get('sel_fruse_freq', 'OD')}"),
        ("Amlodipine", "chk_m_amlo", f"{ss.get('sel_amlo_dose', '5 mg')} {ss.get('sel_amlo_freq', 'OD')}"),
        ("Felodipine", "chk_m_felodipine", f"{ss.get('sel_felod_dose', '5 mg')} {ss.get('sel_felod_freq', 'OD')}"),
        ("Glyprin / Aspirin", "chk_m_glyprin", "100mg OD (Fixed)"),
        ("Atorvastatin", "chk_m_atorva", f"{ss.get('sel_atorva_dose', '40 mg')} {ss.get('sel_atorva_freq', 'ON')}"),
        ("Bisoprolol", "chk_m_biso", f"{ss.get('sel_biso_dose', '2.5 mg')} {ss.get('sel_biso_freq', 'OD')}"),
        ("Metoprolol", "chk_m_metop", f"{ss.get('sel_metop_dose', '50 mg')} {ss.get('sel_metop_freq', 'BD')}"),
        ("Carvedilol", "chk_m_carved", f"{ss.get('sel_carved_dose', '6.25 mg')} {ss.get('sel_carved_freq', 'BD')}"),
        ("Perindopril", "chk_m_perin", f"{ss.get('sel_perin_dose', '4 mg')} {ss.get('sel_perin_freq', 'OD')}"),
        ("Entresto (Sacubitril/Valsartan)", "chk_m_arni", f"{ss.get('sel_arni_dose', '50 mg')} {ss.get('sel_arni_freq', 'BD')}"),
        ("Metformin", "chk_m_metformin", f"{ss.get('sel_met_form', 'IR')} {ss.get('sel_met_dose', '500 mg')} {ss.get('sel_met_freq', 'BD')}"),
        ("Gliclazide", "chk_m_gliclazide", f"{ss.get('sel_glic_form', 'MR')} {ss.get('sel_glic_dose', '60 mg')} {ss.get('sel_glic_freq', 'OD')}"),
        ("Prazosin", "chk_m_prazosin", f"{ss.get('sel_prazo_dose', '1 mg')} {ss.get('sel_prazo_freq', 'TDS')}"),
        ("Zincofer", "chk_m_zincofer", f"{ss.get('sel_zinc_dose', '1 tablet')} {ss.get('sel_zinc_freq', 'OD')}"),
        ("Vit B12 / Folate / Multivitamins", "chk_m_vit", f"{ss.get('sel_vit_dose', '1 tablet')} {ss.get('sel_vit_freq', 'OD')}"),
        ("Syp Morphine", "chk_m_morphine", f"{ss.get('txt_morph_dose', '5mg')} {ss.get('sel_morph_freq', 'PRN')}"),
        ("Paracetamol (PCM)", "chk_m_pcm", f"{ss.get('sel_pcm_dose', '1 g')} {ss.get('sel_pcm_freq', 'QID PRN')}"),
        ("MDI Salbutamol 100mcg", "chk_m_salb_mdi", f"{ss.get('sel_salb_mdi_dose', '2 puffs')} {ss.get('sel_salb_mdi_freq', 'PRN')}"),
        ("MDI Berodual", "chk_m_berodual", f"{ss.get('sel_berodual_dose', '2 puffs')} {ss.get('sel_berodual_freq', 'PRN')}"),
        ("Respimat Spiriva 2.5mcg", "chk_m_spiriva", f"{ss.get('sel_spiriva_dose', '2 puffs')} {ss.get('sel_spiriva_freq', 'OD')}"),
        ("Spiolto Respimat", "chk_m_spiolto", f"{ss.get('sel_spiolto_dose', '2 puffs')} {ss.get('sel_spiolto_freq', 'OD')}"),
    ]

    selected = []
    for name, key, dose in med_map:
        if ss.get(key, False):
            selected.append((name, dose))

    custom_name = str(ss.get("txt_meds_custom", "") or ss.get("txt_inmed_custom", "")).strip()
    if custom_name and ss.get("chk_m_custom", False):
        selected.append(("Additional Discharge Meds", custom_name))

    return selected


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
                return datetime.datetime.strptime(value, fmt).date()
            except ValueError:
                continue
    return None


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
    l_dsi = round(live_hr / live_dbp, 2) if (live_hr > 0 and live_dbp > 0) else 0.0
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
    bp_line = f"BP {live_sbp}/{live_dbp} mmHg (MAP {l_map} mmHg [{m_stat}]{inotropes_phrase} | Shock Index {l_si} | Diastolic Shock Index {l_dsi})" if (live_sbp > 0 and live_dbp > 0) else f"BP 120/80 mmHg (MAP 93.3 mmHg [Target Met]{inotropes_phrase} | Shock Index 0.75)"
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
    txt_first = (ss.get('txt_wr_first_sec13', '') or ss.get('txt_wr_first', '')).strip()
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
    txt_first = (ss.get('txt_wr_first_sec13', '') or ss.get('txt_wr_first', '')).strip()
    _saved_first_snap = ss.get('first_ward_review_snapshot') or {}
    dt_first = (
        _parse_first_review_date(ss.get('dt_wr_first'))
        or _parse_first_review_date(ss.get('dt_wr_first_block'))
        or _parse_first_review_date(_saved_first_snap.get('review_date'))
    )
    str_first = dt_first.strftime('%d/%m/%Y') if dt_first else ''
    if txt_first: dp_lines.append(f'• Ward First Review ({str_first if str_first else "Admission"}): {txt_first}')
    
    txt_predis = ss.get('txt_wr_predis', '').strip()
    dt_predis = ss.get('dt_wr_predis')
    str_predis = dt_predis.strftime('%d/%m/%Y') if dt_predis else ''
    if txt_predis: dp_lines.append(f'• Predischarge Review ({str_predis if str_predis else "Discharge Day"}): {txt_predis}')
    
    fu_cnt = ss.get('followup_review_count', 0)
    _saved_fu_dates = ss.get('saved_followup_dates', {}) or {}
    for i_fu in range(1, fu_cnt + 1):
        t_fu = (ss.get(f'txt_wr_fu_{i_fu}', '') or ss.get(f'txt_wr_followup_{i_fu - 1}', '')).strip()
        d_fu = (
            _parse_first_review_date(ss.get(f'_t6a_fu_date_widget_{i_fu}'))
            or _parse_first_review_date(ss.get(f'_t6e_fu_date_widget_{i_fu}'))
            or _parse_first_review_date(_saved_fu_dates.get(i_fu) or _saved_fu_dates.get(str(i_fu)))
            or _parse_first_review_date(ss.get(f'dt_wr_followup_{i_fu}'))
            or _parse_first_review_date(ss.get(f'dt_wr_followup_{i_fu - 1}'))
        )
        s_fu = d_fu.strftime('%d/%m/%Y') if d_fu else ''
        if t_fu: dp_lines.append(f'• Progress Review #{i_fu} ({s_fu if s_fu else "Ward Day"}): {t_fu}')
        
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
    
    req_o2 = ss.get("sel_resp_oxygen_required") or ss.get("sel_resp_req_o2", "No")
    if "Yes" in str(req_o2):
        prev_m = ss.get("resp_prev_modality", ss.get("sel_resp_init_mode", "Not recorded"))
        prev_f = ss.get("resp_prev_fio2", ss.get("num_oxy_init_fio2", 0))
        prev_pao2 = ss.get("resp_prev_pao2", ss.get("num_oxy_init_pao2", 0.0))
        prev_paco2 = ss.get("resp_prev_paco2", ss.get("num_oxy_init_paco2", 0.0))
        
        act = ss.get("sel_resp_oxygen_action") or ss.get("sel_resp_action", "Maintain")
        if act == "None":
            act = "Maintain"
        
        curr_m = ss.get("resp_curr_modality", ss.get("sel_resp_post_mode", "Not recorded"))
        curr_f = ss.get("resp_curr_fio2", ss.get("num_oxy_post_fio2", 0))
        curr_pao2 = ss.get("resp_curr_pao2", ss.get("num_oxy_post_pao2", 0.0))
        curr_paco2 = ss.get("resp_curr_paco2", ss.get("num_oxy_post_paco2", 0.0))
        
        prev_str = f"{prev_m}"
        if prev_f > 0:
            prev_str += f" ({prev_f}% FiO2)"
        if prev_pao2 > 0:
            prev_str += f" [PaO2 {prev_pao2}]"
        
        curr_str = f"{curr_m}"
        if curr_f > 0:
            curr_str += f" ({curr_f}% FiO2)"
        if curr_pao2 > 0:
            curr_str += f" [PaO2 {curr_pao2}]"
        
        parts.append(f"O2 Support: {prev_str} -> Action: {act} -> Setting: {curr_str}")
        
        o2_target = ss.get("txt_resp_o2_target", "").strip()
        if o2_target:
            parts.append(f"Target: {o2_target}")
        
        o2_rem = ss.get("txt_resp_o2_remarks", "").strip()
        if o2_rem:
            parts.append(f"Remarks: {o2_rem}")
    else:
        parts.append("O2 Support: Not required (Room Air)")
        
    if ss.get("chk_resp_propup_45") or ss.get("chk_prop_up") or ss.get("chk_prop_up_ra"):
        parts.append("Prop up patient (45°)")
    if ss.get("chk_supp_cphysio") or ss.get("chk_supp_cphysio_ra"):
        parts.append("Chest physiotherapy")
    if ss.get("chk_supp_deepbreath") or ss.get("chk_supp_deepbreath_ra"):
        parts.append("Deep breathing exercise")
        
    o2_wean = ss.get("txt_o2_weaned_detail", "").strip()
    dt_o2_w = ss.get("dt_o2_weaned")
    str_o2_w = dt_o2_w.strftime("%d/%m/%Y") if dt_o2_w and hasattr(dt_o2_w, "strftime") else ""
    if o2_wean:
        w_str = f"O2 Weaning: {o2_wean}" + (f" on {str_o2_w}" if str_o2_w else "")
        if w_str not in parts:
            parts.append(w_str)

    max_o2_mod = ss.get("sel_max_o2", "")
    max_fio2_val = ss.get("txt_max_fio2", "").strip()
    o2_dur_val = ss.get("txt_o2_duration", "").strip()
    if max_fio2_val and not o2_wean and "Yes" in str(req_o2):
        parts.append(f"Highest O2 Status ({max_o2_mod}): {max_fio2_val}" + (f" ({o2_dur_val})" if o2_dur_val else ""))

    txt_custom_resp = ss.get("txt_plan_resp", "").strip()
    if txt_custom_resp and txt_custom_resp not in parts:
        parts.append(txt_custom_resp)
        
    nebs = []
    if ss.get("chk_plan_comb_neb"):
        freq = ss.get("sel_plan_comb_freq", "QID")
        nebs.append(f"Neb Combivent ({freq})")
    if ss.get("chk_plan_salb_neb"):
        freq = ss.get("sel_plan_salb_freq", "QID")
        nebs.append(f"Neb Salbutamol 2.5mg ({freq})")
    if ss.get("chk_plan_pulm_neb"):
        dose = ss.get("sel_plan_pulm_dose", "0.5mg BD")
        nebs.append(f"Neb Pulmicort ({dose})")
    if ss.get("chk_plan_gtn_neb"):
        nebs.append("Neb GTN 5mg PRN")
    if ss.get("chk_plan_adren_neb"):
        nebs.append("Neb Adrenaline STAT")
    if ss.get("chk_plan_saline_neb"):
        nebs.append("Neb Hypertonic Saline 3% BD")
    if nebs:
        parts.append("Nebs: " + " | ".join(nebs))
        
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
    st.success("🟢 **VERSION 169 ACTIVE — Single Key Clean mult_fluid_target** — Pre/Post Inotropes Hemodynamics & Chart | Decongestion Strategy & Diuretics | Auto-Calculated I/O & Accumulative Chart")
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
        col_dr1, col_dr2 = st.columns(2)
        with col_dr1:
            mo_in_charge = st.text_input("MO in Charge", value=st.session_state.get("txt_mo_in_charge", ""), key="txt_mo_in_charge", placeholder="e.g. Dr ...")
        with col_dr2:
            spec_in_charge = st.text_input("Specialist in Charge", value=st.session_state.get("txt_spec_in_charge", ""), key="txt_spec_in_charge", placeholder="e.g. Dr ...")
        st.session_state["attending_dr"] = " | ".join(
            [p for p in [f"MO: {mo_in_charge}" if mo_in_charge else "", f"Specialist: {spec_in_charge}" if spec_in_charge else ""] if p]
        )
        attending_dr = st.session_state["attending_dr"]
        vmo_name = st.text_input("AIM Physician", value="Dr. Carmen Koay Gaik Bee", key="txt_vmo_name", disabled=True)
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
            

    st.markdown("---")
    st.subheader("🖼️ Section 5: Radiological & Imaging Investigations")
    st.caption("Record key chest X-ray findings, formal Echocardiogram, CT scans, Ultrasound, and MRI results:")
    col_rad1, col_rad2 = st.columns(2)
    with col_rad1:
        txt_cxr = st.text_area("CXR Findings", value=st.session_state.get("txt_cxr", ""), key="txt_cxr", placeholder="e.g. Cardiomegaly, bilateral cephalisation, batwing pulmonary edema")
    with col_rad2:
        txt_other_rad = st.text_area("Other Imagings (CT / Echo / MRI / Ultrasound)", value=st.session_state.get("txt_other_rad", ""), key="txt_other_rad", placeholder="e.g. Formal Echo: LVEF 30%, severe MR, TR Vmax 3.2 m/s")
    txt_sec6_others = st.text_input("Radiology Remarks / Additional Notes", value=st.session_state.get("txt_sec6_others", ""), key="txt_sec6_others", placeholder="e.g. Previous imaging comparison, pending official radiologist report...")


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
        idx = ss.get("sel_tab6a_followup_index", 1)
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
    st.caption("⚡ **Navigate through the 6 structured Ward Progress sub-tabs below:**")

    tab_w1, tab_w2, tab_w3, tab_w4, tab_w5 = st.tabs([
        "📌 A. Clinical Assessment",
        "🩺 B. POCUS & Haemodynamics",
        "💧 C. Diet, Nutrition, Fluids, Electrolytes & Drainage",
        "⚙️ D. Glycemic Mx, Nursing Care & Direction of Care",
        "📅 E. Ward Progress Notes & Planned Ix/Mx"
    ])

    def _get_saved_followup_date(idx):
        ss = st.session_state
        saved_dates = ss.get("saved_followup_dates", {}) or {}
        return (
            _parse_first_review_date(ss.get(f"_t6a_fu_date_widget_{idx}"))
            or _parse_first_review_date(ss.get(f"_t6e_fu_date_widget_{idx}"))
            or _parse_first_review_date(saved_dates.get(idx) or saved_dates.get(str(idx)))
            or _parse_first_review_date(ss.get(f"dt_wr_followup_{idx}"))
        )

    def _save_followup_date(idx, source="6a"):
        ss = st.session_state
        k6a = f"_t6a_fu_date_widget_{idx}"
        k6e = f"_t6e_fu_date_widget_{idx}"
        selected_date = ss.get(k6a) if source == "6a" else ss.get(k6e)
        if selected_date is None:
            selected_date = ss.get(k6e) if source == "6a" else ss.get(k6a)
        saved_dates = ss.setdefault("saved_followup_dates", {})
        if selected_date is not None:
            saved_dates[idx] = selected_date
            ss[f"dt_wr_followup_{idx}"] = selected_date
            if source == "6a" and k6e in ss:
                ss[k6e] = selected_date
            elif source == "6e" and k6a in ss:
                ss[k6a] = selected_date

    # ==========================================
    # SUB-TAB A: CLINICAL ASSESSMENT & REVIEW
    # ==========================================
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
            on_change=_switch_ward_review
        )

        # ==========================================
        # REVIEW DATE
        # ==========================================
        if sel_ward_review_type == "First Ward Review":
            saved_first = st.session_state.get("first_ward_review_snapshot") or {}
            saved_first_date = saved_first.get("review_date")
            current_first_date = st.session_state.get("dt_wr_first")

            restored_date = (
                _parse_first_review_date(current_first_date)
                or _parse_first_review_date(saved_first_date)
            )

            st.session_state["dt_wr_first"] = restored_date

            dt_wr_first = st.date_input(
                "First Ward Review Date",
                value=restored_date,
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

            def _format_tab6a_fu_label(i):
                d_val = _get_saved_followup_date(i)
                d_str = d_val.strftime("%d/%m/%Y") if d_val else "Date not recorded"
                return f"Follow-Up Review #{i} ({d_str})"

            fu_options_6a = list(range(1, fu_count + 1))
            if st.session_state.get("sel_tab6a_followup_index") not in fu_options_6a:
                st.session_state["sel_tab6a_followup_index"] = 1

            selected_fu_idx = st.selectbox(
                "Select Follow-Up Review",
                fu_options_6a,
                format_func=_format_tab6a_fu_label,
                key="sel_tab6a_followup_index",
                on_change=_switch_ward_review
            )

            # ==========================================
            # PERMANENT FOLLOW-UP REVIEW DATE STORAGE
            # ==========================================
            if "saved_followup_dates" not in st.session_state:
                st.session_state["saved_followup_dates"] = {}

            saved_dates = st.session_state["saved_followup_dates"]

            widget_key = f"_t6a_fu_date_widget_{selected_fu_idx}"
            saved_date = _get_saved_followup_date(selected_fu_idx)

            if widget_key not in st.session_state or st.session_state[widget_key] is None:
                st.session_state[widget_key] = saved_date

            dt_wr_followup = st.date_input(
                f"Follow-Up Review #{selected_fu_idx} Date",
                value=st.session_state.get(widget_key),
                format="DD/MM/YYYY",
                key=widget_key,
                on_change=_save_followup_date,
                args=(selected_fu_idx, "6a")
            )

            if dt_wr_followup is not None:
                saved_dates[selected_fu_idx] = dt_wr_followup

            st.session_state[
                f"dt_wr_followup_{selected_fu_idx}"
            ] = dt_wr_followup

            review_date_str = (
                dt_wr_followup.strftime("%d/%m/%Y")
                if dt_wr_followup else ""
            )

            st.info(
                "Follow-Up Ward Review selected. "
                f"Review date: {review_date_str or 'Not recorded'}"
            )

        first_attending_mo = st.text_input(
            "Mo Incharged",
            key="txt_first_attending_mo"
        )

        st.markdown("---")
        st.markdown("#### 1. General Condition & Physical Examination (O/E)")
        txt_examination = st.text_area("Physical Examination Findings (O/E)", value="", key="txt_examination", placeholder="e.g. Alert, pink, non-jaundiced. Chest: Bilateral coarse crepitive rhonchi at bases. CVS: S1 S2 dual, no murmur. Abdomen: Soft, non-tender, no hepatosplenomegaly. Legs: Mild bilateral pitting edema.")

        st.markdown("#### 2. Vitals, Hemodynamics & Bedside Monitoring")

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
            sel_pt_color = st.selectbox("Periphery / Color", ["Pink", "Pale", "Flushed", "Jaundiced", "Cyanosed"], key="sel_pt_color")
            mult_resp_pattern = st.multiselect("Respiratory Pattern (Select all that apply)", ["Labored", "Tachypnoeic", "Kussmaul", "Cheyne-Stokes", "Mouth breathing", "Purse lip", "Abdominal breathing", "Shallow", "Normal / Unlabored"], default=["Normal / Unlabored"], key="mult_resp_pattern")
            sel_pulse_vol = st.selectbox("Pulse Volume", ["Normal", "Bounding", "Fair", "Feeble", "Not detected"], key="sel_pulse_vol")
            sel_pulse_rhythm = st.selectbox("Pulse Rhythm", ["Regular", "Regularly Irregular", "Irregularly Irregular"], key="sel_pulse_rhythm")

        with col_v2:
            sel_gcs_loc = st.selectbox("Level of Consciousness", ["Active / Alert", "Lethargy", "Stupor", "Agitated", "Drowsy", "Unresponsive"], key="sel_gcs_loc")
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
            num_paco2_mmHg = st.number_input("PaCO2 (mmHg) [from ABG]", min_value=0.0, max_value=200.0, value=0.0, step=1.0, key="num_paco2_mmHg")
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
        txt_sec2_others = st.text_input("Section 2 Remarks / Additional Vitals Notes", value="", key="txt_sec2_others", placeholder="e.g. Temperature trend, CRT remarks, peripheral perfusion details...")

        st.markdown("---")

        st.subheader("📊 Section 3: Live Auto-Calculated Haemodynamic Parameters & Dual Renal Formulas")
        calc_map = round(num_dbp_mmHg + (num_sbp_mmHg - num_dbp_mmHg) / 3.0, 1) if num_sbp_mmHg > 0 else 0.0
        calc_shock_index = round(num_hr_bpm / num_sbp_mmHg, 2) if num_sbp_mmHg > 0 else 0.0
        calc_pf_ratio = round(num_pao2_mmHg / (num_fio2_pct / 100.0), 1) if num_fio2_pct > 0 else 0.0
        calc_sf_ratio = round((num_spo2_pct / num_fio2_pct) * 100.0, 1) if num_fio2_pct > 0 else 0.0
        calc_rox_index = round((num_spo2_pct / num_fio2_pct) / (num_rr_min if num_rr_min > 0 else 1.0), 2) if num_fio2_pct > 0 else 0.0

        pA_O2 = (num_fio2_pct / 100.0) * (760.0 - 47.0) - (num_paco2_mmHg / 0.8)
        calc_aa_gradient = round(pA_O2 - num_pao2_mmHg, 1)

        calc_dsi = round(num_hr_bpm / num_dbp_mmHg, 2) if (num_hr_bpm > 0 and num_dbp_mmHg > 0) else 0.0

        c_m1, c_m2, c_m3 = st.columns(3)
        with c_m1:
            st.metric("Calculated MAP", f"{calc_map} mmHg", delta="Target Met" if (calc_map >= num_target_map and num_target_map > 0) else ("Below Target" if num_target_map > 0 else "Normal"))
            st.metric("Shock Index (HR/SBP)", f"{calc_shock_index}", delta="Elevated (> 0.9)" if calc_shock_index > 0.9 else "Normal (< 0.9)")
            st.metric("Diastolic Shock Index (HR/DBP)", f"{calc_dsi}", delta="Elevated (> 2.0)" if calc_dsi > 2.0 else "Normal (< 2.0)")
        with c_m2:
            st.metric("P/F Ratio (PaO2/FiO2)", f"{calc_pf_ratio}", delta="PaO2/FiO2 Index")
            st.metric("ROX Index (SpO2/FiO2/RR)", f"{calc_rox_index}", delta="Low Risk (> 4.88)" if calc_rox_index >= 4.88 else "High HFNC Failure (< 3.85)")
        with c_m3:
            st.metric("A-a Gradient", f"{calc_aa_gradient} mmHg")
            st.caption("💡 *Patient CrCl & eGFR are calculated in the Antibiotic Renal Dosing section (Tab 5).*" )

        st.markdown("---")

        # 🫀 ECG Block
        st.subheader("🫀 ECG & Cardiac Rhythm")
        txt_ecg = st.text_area("ECG Findings", value="", key="txt_ecg", placeholder="e.g. Sinus rhythm, Q waves in V1-V3, T wave inversions")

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
                    "rox_index": calc_rox_index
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
                    "review_number": selected_fu_idx,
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
                    "rox_index": calc_rox_index
                }
                st.session_state["followup_review_snapshots"][
                    selected_fu_idx
                ] = fu_snapshot
                st.success(
                    f"Follow-Up Review #{selected_fu_idx} saved successfully."
                )

    with tab_w2:
        st.subheader("🩺 Section 5: POCUS Assessments & Haemodynamic Monitoring")

        st.markdown("#### 1. Lung POCUS (12-Zone Score /36 vs Anterior 8-Zone /24)")
        sel_pocus_lung_status = st.selectbox("Lung POCUS Assessment Status", ["Not Done", "Done"], key="sel_pocus_lung_status")
        if sel_pocus_lung_status == "Done":
            rad_lung_mode = st.radio("Lung POCUS Assessment Mode", ["12-Zone Assessment (Score /36)", "Anterior 8-Zone Assessment (/24)"], key="rad_lung_mode")
        # ADDITION: interactive regional scoring; original non-POCUS sections unchanged.
        _lus_mode = st.session_state.get("rad_lung_mode", "12-Zone Assessment (Score /36)")
        _lus_count = 4 if "8-Zone" in _lus_mode else 6
        _lus_names = ["Upper anterior", "Lower anterior", "Upper lateral", "Lower lateral", "Upper posterior", "Lower posterior"]
        if st.session_state.get("sel_pocus_lung_status") == "Done":
            st.caption("Interactive zone scores (0–3). Unassessed zones are not counted as zero.")
            _lus_rows = []
            _lus_values = []
            _lung_cols = st.columns(2)
            for _side, _col in zip(("Right", "Left"), _lung_cols):
                with _col:
                    st.markdown(f"#### 🫁 {_side} lung")
                    st.caption("Tap a zone tile, then select its ultrasound pattern below.")
                    _tiles = st.columns(2)
                    for _idx in range(_lus_count):
                        _key = f"pocus_lus_{_side}_{_idx}"
                        _value = st.session_state.get(_key)
                        _tile_text = f"{_lus_names[_idx]}\n" + (f"Score {_value}" if _value is not None else "Not assessed")
                        if _tiles[_idx % 2].button(_tile_text, key=f"lus_zone_btn_{_side}_{_idx}", use_container_width=True):
                            st.session_state["pocus_lus_active"] = (_side, _idx)
                    st.caption("Upper/lower anterior, lateral and (if enabled) posterior zone tiles.")
            _active_side, _active_idx = st.session_state.get("pocus_lus_active", ("Right", 0))
            if _active_idx >= _lus_count:
                _active_side, _active_idx = "Right", 0
            st.markdown(f"**Selected zone: {_active_side} · {_lus_names[_active_idx]}**")
            _score_cols = st.columns(5)
            for _score in range(4):
                if _score_cols[_score].button(f"Score {_score}", key=f"lus_assign_{_score}", use_container_width=True):
                    st.session_state[f"pocus_lus_{_active_side}_{_active_idx}"] = _score
                    st.rerun()
            if _score_cols[4].button("Clear zone", key="lus_clear_zone", use_container_width=True):
                st.session_state.pop(f"pocus_lus_{_active_side}_{_active_idx}", None)
                st.rerun()
            st.caption("0 A-lines | 1 Separated B-lines | 2 Coalescent B-lines | 3 Consolidation")
            for _side in ("Right", "Left"):
                for _idx in range(_lus_count):
                    _value = st.session_state.get(f"pocus_lus_{_side}_{_idx}")
                    if _value is not None:
                        _lus_values.append(_value)
            for _idx in range(_lus_count):
                _row = {"Region": _lus_names[_idx]}
                for _side in ("Right", "Left"):
                    _v = st.session_state.get(f"pocus_lus_{_side}_{_idx}")
                    _row[_side] = str(_v) if _v is not None else "—"
                _lus_rows.append(_row)
            st.table(_lus_rows)
            _lus_max = _lus_count * 6
            _lus_total = sum(_lus_values)
            st.metric("Calculated LUS", f"{_lus_total}/{_lus_max}", f"{len(_lus_values)}/{_lus_count * 2} zones assessed", delta_color="off")
            if len(_lus_values) != _lus_count * 2:
                st.warning("Incomplete LUS: total is provisional; do not interpret missing regions as normal.")
            # Existing report/export field retained and updated from selected zones.
            st.session_state["num_lus_score"] = _lus_total

        col_lung_left, col_lung_right = st.columns([1.15, 1.35])
        with col_lung_left:
            if sel_pocus_lung_status == "Done":
                num_lus_score = st.session_state.get("num_lus_score", 0)
                st.caption(f"Auto-calculated LUS: {num_lus_score} (see regional scoring table above)")
                txt_pocus_lung = st.text_area("Lung POCUS Zone Findings & Details", value="", key="txt_pocus_lung", placeholder="e.g. R1-R4: A-lines; R5-R6 & L5-L6: Coalescent B-lines with small subpleural consolidation")
        with col_lung_right:
            with st.expander("🖼️ LUS Reference (Zones & Scoring 0–3)", expanded=True):
                st.markdown(
                    "<div style='display:flex;gap:8px;align-items:flex-start;flex-wrap:wrap;'>"
                    "<div style='flex:1;min-width:140px;text-align:center;'>"
                    "<img src='data:image/jpeg;base64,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' style='width:100%;border-radius:6px;border:1px solid #cbd5e1;'/>"
                    "<div style='font-size:11px;color:#475569;margin-top:2px;'>LUS 6-Zone Areas per Lung</div>"
                    "</div>"
                    "<div style='flex:1;min-width:140px;text-align:center;'>"
                    "<img src='data:image/jpeg;base64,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' style='width:100%;border-radius:6px;border:1px solid #cbd5e1;'/>"
                    "<div style='font-size:11px;color:#475569;margin-top:2px;'>LUS Scoring System (0–3 / Total 0–36)</div>"
                    "</div>"
                    "</div>",
                    unsafe_allow_html=True,
                )

        st.markdown("#### 2. Vascular POCUS & VExUS Venous Congestion Grade")
        col_vex_left, col_vex_right = st.columns([1.0, 1.5])
        with col_vex_left:
            sel_pocus_vessels_status = st.selectbox("Vascular / IVC POCUS Status", ["Not Done", "Done"], key="sel_pocus_vessels_status")
            if sel_pocus_vessels_status == "Done":
                num_ivc_diam = st.number_input("IVC Diameter (cm)", min_value=0.0, max_value=5.0, value=0.0, step=0.1, key="num_ivc_diam")
                sel_ivc_coll = st.selectbox("IVC Collapsibility", ["Not Examined", "Collapsible >50%", "Collapsible <50%", "Distended"], key="sel_ivc_coll")
                st.markdown("**Interactive VExUS Doppler grading**")
                _vex_patterns = {
                    "Hepatic": ["Not assessed", "Normal: S > D", "Mild: S < D, antegrade", "Severe: S reversal"],
                    "Portal": ["Not assessed", "Normal: pulsatility <30%", "Mild: 30–<50%", "Severe: ≥50%"],
                    "Intrarenal": ["Not assessed", "Normal: continuous", "Mild: discontinuous biphasic", "Severe: discontinuous monophasic"],
                }
                _vex_choices = {}
                for _vessel, _options in _vex_patterns.items():
                    st.markdown(f"**{_vessel} vein**")
                    _vcols = st.columns(4)
                    for _vi, _opt in enumerate(_options):
                        _label = ["Not assessed", "Normal", "Mild", "Severe"][_vi]
                        if _vcols[_vi].button(_label, key=f"vex_button_{_vessel}_{_vi}", use_container_width=True):
                            st.session_state[f"pocus_vex_{_vessel}"] = _opt
                            st.rerun()
                    _vex_choices[_vessel] = st.session_state.get(f"pocus_vex_{_vessel}", "Not assessed")
                    st.caption(_vex_choices[_vessel])
                _vex_grade = None
                if num_ivc_diam > 0 and num_ivc_diam < 2:
                    _vex_grade = 0
                elif num_ivc_diam >= 2 and all(_x != "Not assessed" for _x in _vex_choices.values()):
                    _vex_grade = min(3, 1 + sum(_x.startswith("Severe") for _x in _vex_choices.values()))
                _vex_labels = ["None / Grade 0", "Mild Venous Congestion (Grade 1)", "Moderate Venous Congestion (Grade 2)", "Severe Venous Congestion (Grade 3)"]
                if _vex_grade is not None:
                    st.session_state["sel_vexus_grade"] = _vex_labels[_vex_grade]
                    st.success(f"Calculated VExUS: Grade {_vex_grade}")
                else:
                    st.warning("VExUS incomplete: enter IVC diameter and all Doppler patterns. The grade below is manual until complete.")
                sel_vexus_grade = st.selectbox("VExUS Overall Venous Congestion Grade", ["Not Done", "None / Grade 0", "Mild Venous Congestion (Grade 1)", "Moderate Venous Congestion (Grade 2)", "Severe Venous Congestion (Grade 3)"], key="sel_vexus_grade")
        with col_vex_right:
            with st.expander("🖼️ VExUS Doppler Reference Chart (Grades 0–3)", expanded=True):
                st.markdown(
                    "<img src='data:image/jpeg;base64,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' style='width:100%;border-radius:6px;border:1px solid #cbd5e1;'/>"
                    "<div style='font-size:11px;color:#475569;margin-top:2px;text-align:center;'>Hepatic, Portal & Intra-Renal Venous Doppler Grading</div>",
                    unsafe_allow_html=True,
                )

        st.markdown("#### 3. Deep Vein Assessment (DVT POCUS)")
        sel_dvt_status = st.selectbox("DVT POCUS Assessment Status", ["Not Done", "Done"], key="sel_dvt_status")
        if sel_dvt_status == "Done":
            col_dvt1, col_dvt2 = st.columns(2)
            with col_dvt1:
                sel_pop_l = st.selectbox("Popliteal Vein Left", ["Compressible [No DVT]", "Non-compressible [DVT Present]", "Not Examined"], key="sel_pop_l")
                sel_pop_r = st.selectbox("Popliteal Vein Right", ["Compressible [No DVT]", "Non-compressible [DVT Present]", "Not Examined"], key="sel_pop_r")
            with col_dvt2:
                sel_fem_l = st.selectbox("Femoral Vein Left", ["Compressible [No DVT]", "Non-compressible [DVT Present]", "Not Examined"], key="sel_fem_l")
                sel_fem_r = st.selectbox("Femoral Vein Right", ["Compressible [No DVT]", "Non-compressible [DVT Present]", "Not Examined"], key="sel_fem_r")
            txt_dvt_remarks = st.text_input("DVT POCUS Remarks / Findings", value="", key="txt_dvt_remarks", placeholder="e.g. Suspicious thrombus in Right Popliteal Vein, non-compressible")

        st.markdown("#### 4. Cardiac POCUS & Dynamic Haemodynamics (PLR Protocol)")
        sel_pocus_heart_status = st.selectbox("Cardiac POCUS Status", ["Not Done", "Done"], key="sel_pocus_heart_status")
        if sel_pocus_heart_status == "Done":
            txt_pocus_heart = st.text_area("Cardiac POCUS Findings (LV EF%, RV size/strain, Pericardial fluid, Valves)", value="", key="txt_pocus_heart", placeholder="e.g. Visually moderately impaired LV EF ~35%, normal RV size, no pericardial effusion")

        sel_vti_status = st.selectbox("VTI / PLR Challenge Assessment Status", ["Not Done", "Done"], key="sel_vti_status")
        if sel_vti_status == "Done":
            col_plr1, col_plr2, col_plr3 = st.columns(3)
            with col_plr1:
                num_vti_pre = st.number_input("VTI Pre-PLR / Challenge (cm)", min_value=0.0, max_value=100.0, value=0.0, step=0.5, key="num_vti_pre")
                num_sv_pre = st.number_input("Stroke Volume Pre (mL)", min_value=0.0, max_value=200.0, value=0.0, step=1.0, key="num_sv_pre")
                num_co_pre = st.number_input("Cardiac Output Pre (L/min)", min_value=0.0, max_value=20.0, value=0.0, step=0.1, key="num_co_pre")
            with col_plr2:
                num_vti_post = st.number_input("VTI Post-PLR / Challenge (cm)", min_value=0.0, max_value=100.0, value=0.0, step=0.5, key="num_vti_post")
                num_sv_post = st.number_input("Stroke Volume Post (mL)", min_value=0.0, max_value=200.0, value=0.0, step=1.0, key="num_sv_post")
                num_co_post = st.number_input("Cardiac Output Post (L/min)", min_value=0.0, max_value=20.0, value=0.0, step=0.1, key="num_co_post")

            vti_chg_pct = round(((num_vti_post - num_vti_pre) / num_vti_pre) * 100.0, 1) if num_vti_pre > 0 else 0.0
            sv_chg_pct = round(((num_sv_post - num_sv_pre) / num_sv_pre) * 100.0, 1) if num_sv_pre > 0 else 0.0
            co_chg_pct = round(((num_co_post - num_co_pre) / num_co_pre) * 100.0, 1) if num_co_pre > 0 else 0.0

            with col_plr3:
                st.metric("Δ VTI % Post-PLR", f"{vti_chg_pct}%", delta="Fluid Responsive (>10-15%)" if vti_chg_pct >= 10.0 else "Non-Responsive (<10%)")
                st.caption(f"Δ SV: {sv_chg_pct}% | Δ CO: {co_chg_pct}% post-PLR")
                txt_plr_comment = st.text_input("Fluid Responsiveness / Tolerance Comment", value="", key="txt_plr_comment", placeholder="e.g. Fluid Responsive (ΔVTI 16.7%), Fluid Tolerant")

        st.markdown("### 🧠 Clinical & Ultrasound Interpretations")
        txt_interp_fluid_hemo_status = st.text_area("Fluid & Hemodynamic Status", value="", key="txt_interp_fluid_hemo_status", placeholder="e.g. Hypervolemic with venous congestion (VExUS Grade 2), fluid responsive on PLR challenge")
        txt_overall_interpretation = st.text_area("Overall Clinical Interpretation & Master Impression", value="", key="txt_overall_interpretation", placeholder="e.g. Acute Decompensated Heart Failure secondary to NSTEMI with AKI Stage 2")
        txt_sec5_others = st.text_input("Section 5 POCUS Remarks / Additional Scan Notes", value="", key="txt_sec5_others", placeholder="e.g. Other organ POCUS, pleural effusion tap notes, serial VExUS comparison...")

        st.markdown("---")

        # Circulatory & Inotropes Support
        st.subheader("🚑 Section 8: Inotropic / Vasopressor Support & Interactive Calculator")
        sel_inotropes_needed = st.selectbox("Inotropic / Vasopressor Support Needed in Ward?", ["No", "Yes"], key="sel_inotropes_needed")
        if sel_inotropes_needed == "Yes":
            mult_inotropes_ward = st.multiselect("Select Active Vasopressors / Inotropes:", ["Noradrenaline", "Adrenaline", "Vasopressin", "Dobutamine", "Dopamine", "Milrinone", "Isoprenaline"], default=["Noradrenaline"], key="mult_inotropes_ward")
            
            c_ino_action, c_t_map, c_t_dbp = st.columns([1.5, 1, 1])
            with c_ino_action:
                sel_plan_ino_action = st.selectbox("Inotropic Support Action Plan", ["Keep Same / Maintain", "Titrate Up / Increase", "Reduce / Wean Down", "Off / Discontinue", "Initiate New Agent"], key="sel_plan_ino_action")
            with c_t_map:
                num_plan_target_map = st.number_input("Target MAP Goal (mmHg)", min_value=0.0, max_value=120.0, value=0.0, step=5.0, key="num_plan_target_map")
            with c_t_dbp:
                num_plan_target_dbp = st.number_input("Target DBP Goal (mmHg)", min_value=0.0, max_value=120.0, value=0.0, step=5.0, key="num_plan_target_dbp")

            txt_inotropes_remarks = st.text_input("Inotropic Support Remarks / Perfusion Goals", value="", key="txt_inotropes_remarks", placeholder=f"e.g. Aim MAP > {num_plan_target_map} mmHg, DBP > {num_plan_target_dbp} mmHg, CRT < 2s, wean as tolerated")

            def _show_ino_dose_alert(agent_name, dose_val):
                if dose_val <= 0:
                    return
                if agent_name == "Noradrenaline":
                    if dose_val > 0.25:
                        st.error(f"🚨 **HIGH DOSE ALERT!** Noradrenaline {dose_val:.2f} mcg/kg/min (> 0.25). Monitor MAP & peripheral perfusion closely!")
                    elif dose_val > 0.10:
                        st.warning(f"⚠️ **Moderate-High Dose:** Noradrenaline {dose_val:.2f} mcg/kg/min (Standard: 0.01 – 0.10, High: > 0.25).")
                    else:
                        st.success(f"✅ Low-to-Standard Dose: Noradrenaline {dose_val:.2f} mcg/kg/min.")
                elif agent_name == "Adrenaline":
                    if dose_val > 0.05:
                        st.warning(f"⚠️ **High Dose Alert!** Adrenaline {dose_val:.2f} mcg/kg/min (> 0.05). Watch for tachycardia & lactate rise.")
                    else:
                        st.success(f"✅ Low-to-Standard Dose: Adrenaline {dose_val:.2f} mcg/kg/min.")
                elif agent_name == "Vasopressin":
                    if dose_val > 0.03:
                        st.warning(f"⚠️ **High Dose Alert!** Vasopressin {dose_val:.3f} u/min exceeds standard vasoplegic shock rate (0.01 – 0.03 u/min).")
                    else:
                        st.success(f"✅ Standard Fixed Dose: Vasopressin {dose_val:.3f} u/min.")
                elif agent_name == "Dobutamine":
                    if dose_val > 10.0:
                        st.warning(f"⚠️ **High Dose Alert!** Dobutamine {dose_val:.2f} mcg/kg/min (> 10.0). Monitor for arrhythmia & hypotension.")
                    elif dose_val > 5.0:
                        st.info(f"ℹ️ Moderate-High Dose: Dobutamine {dose_val:.2f} mcg/kg/min (Low: 2 – 5, High: 5.1 – 20).")
                    else:
                        st.success(f"✅ Low-to-Standard Dose: Dobutamine {dose_val:.2f} mcg/kg/min.")
                elif agent_name == "Dopamine":
                    if dose_val > 10.0:
                        st.warning(f"⚠️ **High Dose Alert!** Dopamine {dose_val:.2f} mcg/kg/min (> 10.0). High arrhythmia risk.")
                    else:
                        st.success(f"✅ Standard Dose: Dopamine {dose_val:.2f} mcg/kg/min.")

            def _apply_ino_to_field(target_key, summary_text):
                st.session_state[target_key] = summary_text

            st.markdown("#### 🧮 Interactive Inotrope & Vasopressor Dosage & Rate Auto-Calculator")
            st.caption("⚡ Enter actual patient weight and either target dose or pump rate, then click Apply to fill Pre- or Post-Adjustment Dose & Rate:")

            with st.expander("💡 Inotrope & Vasopressor Quick Reference — HSJ 2026 (Highlighted Standard Dilution & Low → High Dose)", expanded=True):
                st.markdown(
                    """
                    <div style="overflow-x:auto;font-size:12px;">
                    <table style="width:100%;border-collapse:collapse;border:1px solid #cbd5e1;">
                      <thead>
                        <tr style="background:#1e3a5f;color:#ffffff;text-align:left;">
                          <th style="padding:7px 8px;border:1px solid #cbd5e1;">Agent</th>
                          <th style="padding:7px 8px;border:1px solid #cbd5e1;">⭐ Standard Dilution (Highlighted)</th>
                          <th style="padding:7px 8px;border:1px solid #cbd5e1;">Other Dilutions</th>
                          <th style="padding:7px 8px;border:1px solid #cbd5e1;">Low → High Dose Range</th>
                          <th style="padding:7px 8px;border:1px solid #cbd5e1;">Alert / Key Remarks</th>
                        </tr>
                      </thead>
                      <tbody>
                        <tr>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:700;">Noradrenaline</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;background:#fef3c7;font-weight:700;color:#92400e;">4 mg in 50 mL D5/NSD5<br>(80 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">DS: 8 mg/50 mL (160 mcg/mL)<br>QS: 16 mg/50 mL (320 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;"><b>0.05 → 2.0 mcg/kg/min</b><br><span style="color:#16a34a;">Low: 0.05–0.1</span> | <span style="color:#ca8a04;">Mod: 0.1–0.25</span> | <span style="color:#dc2626;">High: &gt;0.25</span></td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">🚨 Alert &gt;0.25 mcg/kg/min; CVL preferred; avoid NaHCO3</td>
                        </tr>
                        <tr>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:700;">Adrenaline</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;background:#fef3c7;font-weight:700;color:#92400e;">3 mg in 50 mL NS/D5<br>(60 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">DS: 6 mg/50 mL (120 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;"><b>0.05 → 1.0 mcg/kg/min</b><br><span style="color:#16a34a;">Low: 0.05</span> | <span style="color:#dc2626;">High: &gt;0.05–1.0</span></td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">⚠️ Alert &gt;0.05 mcg/kg/min; CVL preferred; avoid NaHCO3</td>
                        </tr>
                        <tr>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:700;">Vasopressin</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;background:#fef3c7;font-weight:700;color:#92400e;">20 IU in 50 mL NS/D5<br>(0.4 IU/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">Conc: 50 IU/50 mL (1 IU/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;"><b>0.01 → 0.04 IU/min</b> (fixed, non-weight)<br>0.01=1.5 | 0.02=3.0 | 0.03=4.5 | 0.04=6.0 mL/h</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">⚠️ &gt;0.04 IU/min salvage only (ischemia risk); wean 0.01 q30–60 min</td>
                        </tr>
                        <tr>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:700;">Dobutamine</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;background:#fef3c7;font-weight:700;color:#92400e;">250 mg in 50 mL D5/NS<br>(5,000 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">DS: 500 mg/50 mL (10,000 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;"><b>0.5 → 20 mcg/kg/min</b> [max 40]<br><span style="color:#16a34a;">Low: 2–5</span> | <span style="color:#ca8a04;">Mod: 5–10</span> | <span style="color:#dc2626;">High: &gt;10</span></td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">⚠️ Alert &gt;10 mcg/kg/min; mild pink colour OK; avoid NaHCO3</td>
                        </tr>
                        <tr>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:700;">Dopamine</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;background:#fef3c7;font-weight:700;color:#92400e;">200 mg in 50 mL NS/D5<br>(4,000 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">DS: 400 mg/50 mL (8,000 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;"><b>1 → 20 mcg/kg/min</b><br><span style="color:#16a34a;">Low: 1–5</span> | <span style="color:#ca8a04;">Mod: 5–10</span> | <span style="color:#dc2626;">High: &gt;10</span></td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">⚠️ Alert &gt;10 mcg/kg/min; extravasation risk; avoid NaHCO3</td>
                        </tr>
                        <tr>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:700;">Milrinone</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;background:#fef3c7;font-weight:700;color:#92400e;">10 mg in 50 mL NS/D5<br>(200 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">—</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;"><b>0.125 → 0.75 mcg/kg/min</b></td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">Renally adjust; monitor hypotension</td>
                        </tr>
                      </tbody>
                    </table>
                    <div style="font-size:10px;color:#64748b;margin-top:4px;">Ref: Quick Reference Guide — Adult Inotropes &amp; Vasopressor Infusion Dosing Charts, Jabatan Farmasi Hospital Seberang Jaya (v1, 2026).</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            c_ic1, c_ic2 = st.columns([1.5, 2.5])
            with c_ic1:
                sel_vp_agent = st.selectbox("Select Vasopressor / Inotrope Agent", ["Noradrenaline", "Adrenaline", "Vasopressin", "Dobutamine", "Dopamine", "Milrinone"], key="sel_vp_agent")
                wt_default = float(st.session_state.get("num_pt_weight_kg") or 0.0)
                num_pt_wt_ino = st.number_input("Patient Weight for Inotrope Dosing (kg)", min_value=0.0, max_value=250.0, value=wt_default, step=0.5, key="num_pt_wt_ino")
                if sel_vp_agent != "Vasopressin" and num_pt_wt_ino <= 0:
                    st.warning("Enter patient weight (kg) above to calculate weight-based dosing.")

            with c_ic2:
                if sel_vp_agent == "Noradrenaline":
                    sel_ino_conc = st.selectbox("Preparation / Concentration", ["Standard (4 mg in 50 mL = 80 mcg/mL)", "Double Strength (8 mg in 50 mL = 160 mcg/mL)", "Quad Strength (16 mg in 50 mL = 320 mcg/mL)"], key="sel_ino_conc_norad")
                    conc_mcg_ml = 80.0 if "Standard" in sel_ino_conc else (160.0 if "Double" in sel_ino_conc else 320.0)
                    unit_str = "mcg/kg/min"
                elif sel_vp_agent == "Adrenaline":
                    sel_ino_conc = st.selectbox("Preparation / Concentration", ["Standard HSJ 2026 (3 mg in 50 mL = 60 mcg/mL)", "Double Strength (6 mg in 50 mL = 120 mcg/mL)"], key="sel_ino_conc_adren")
                    conc_mcg_ml = 60.0 if "3 mg" in sel_ino_conc else 120.0
                    unit_str = "mcg/kg/min"
                elif sel_vp_agent == "Vasopressin":
                    sel_ino_conc = st.selectbox("Preparation / Concentration", ["Standard HSJ 2026 (20 units in 50 mL = 0.4 u/mL)", "Concentrated (50 units in 50 mL = 1.0 u/mL)"], key="sel_ino_conc_vaso")
                    conc_mcg_ml = 0.4 if "20 units" in sel_ino_conc else 1.0
                    unit_str = "u/min"
                elif sel_vp_agent == "Dobutamine":
                    sel_ino_conc = st.selectbox("Preparation / Concentration", ["Standard (250 mg in 50 mL = 5,000 mcg/mL)", "Double Strength (500 mg in 50 mL = 10,000 mcg/mL)"], key="sel_ino_conc_dobu")
                    conc_mcg_ml = 5000.0 if "250 mg" in sel_ino_conc else 10000.0
                    unit_str = "mcg/kg/min"
                elif sel_vp_agent == "Dopamine":
                    sel_ino_conc = st.selectbox("Preparation / Concentration", ["Standard (200 mg in 50 mL = 4,000 mcg/mL)", "Double Strength (400 mg in 50 mL = 8,000 mcg/mL)"], key="sel_ino_conc_dopa")
                    conc_mcg_ml = 4000.0 if "200 mg" in sel_ino_conc else 8000.0
                    unit_str = "mcg/kg/min"
                else:
                    sel_ino_conc = st.selectbox("Preparation / Concentration", ["Standard (10 mg in 50 mL = 200 mcg/mL)"], key="sel_ino_conc_mil")
                    conc_mcg_ml = 200.0
                    unit_str = "mcg/kg/min"
                if sel_vp_agent == "Vasopressin" and conc_mcg_ml == 0.4:
                    _prep_note = "20 IU (1 amp) top up to 50 mL NS/D5 = 0.4 IU/mL | 0.01 = 1.5 mL/h · 0.02 = 3.0 mL/h · 0.03 = 4.5 mL/h · 0.04 = 6.0 mL/h"
                elif sel_vp_agent == "Vasopressin":
                    _prep_note = "50 IU top up to 50 mL NS = 1.0 IU/mL | 0.01 = 0.6 mL/h · 0.03 = 1.8 mL/h · 0.04 = 2.4 mL/h"
                else:
                    _prep_note = f"{sel_ino_conc} | Final concentration: {conc_mcg_ml:g} mcg/mL"
                st.markdown(
                    f"<div style='background:#eff6ff;border-left:4px solid #2563eb;padding:8px 10px;border-radius:4px;font-size:12px;margin-top:4px;'>"
                    f"<b>ℹ️ Bedside Preparation Detail:</b> {_prep_note}</div>",
                    unsafe_allow_html=True,
                )

            c_cal1, c_cal2 = st.columns(2)
            with c_cal1:
                st.markdown("**1️⃣ Option A: Dose → Pump Rate (mL/hr)**")
                num_inp_wt_dose = st.number_input(f"Target Dose ({unit_str})", min_value=0.00, max_value=30.00, value=0.00, step=0.01, format="%.2f", key="num_inp_wt_dose")
                if num_inp_wt_dose > 0 and (sel_vp_agent == "Vasopressin" or num_pt_wt_ino > 0):
                    if sel_vp_agent == "Vasopressin":
                        calc_pump_rate = round((num_inp_wt_dose * 60.0) / conc_mcg_ml, 1)
                    else:
                        calc_pump_rate = round((num_inp_wt_dose * num_pt_wt_ino * 60.0) / conc_mcg_ml, 1)
                    st.metric("⚡ Auto-Calculated Pump Rate", f"{calc_pump_rate} mL/hr", delta=f"{num_inp_wt_dose} {unit_str}")
                    _show_ino_dose_alert(sel_vp_agent, num_inp_wt_dose)
                    _opt_a_text = f"{sel_vp_agent} {num_inp_wt_dose:g} {unit_str} ({calc_pump_rate} mL/hr)"
                    c_ap1, c_ap2 = st.columns(2)
                    with c_ap1:
                        st.button("Apply → Pre-Adj", key="btn_apply_ino_a_pre", on_click=_apply_ino_to_field, args=("txt_plan_ino_init_dose", _opt_a_text))
                    with c_ap2:
                        st.button("Apply → Post-Adj", key="btn_apply_ino_a_post", on_click=_apply_ino_to_field, args=("txt_plan_ino_final_dose", _opt_a_text))
                else:
                    st.caption("Enter dose (and weight if weight-based) to calculate rate.")

            with c_cal2:
                st.markdown("**2️⃣ Option B: Pump Rate (mL/hr) → Dose**")
                num_inp_rate_val = st.number_input("Infusion Pump Rate (mL/hr)", min_value=0.0, max_value=200.0, value=0.0, step=0.5, key="num_inp_rate_val")
                if num_inp_rate_val > 0 and (sel_vp_agent == "Vasopressin" or num_pt_wt_ino > 0):
                    if sel_vp_agent == "Vasopressin":
                        calc_dose_back = round((num_inp_rate_val * conc_mcg_ml) / 60.0, 3)
                    else:
                        calc_dose_back = round((num_inp_rate_val * conc_mcg_ml) / (num_pt_wt_ino * 60.0), 3)
                    st.metric("⚡ Auto-Calculated Dose", f"{calc_dose_back} {unit_str}", delta=f"{num_inp_rate_val} mL/hr")
                    _show_ino_dose_alert(sel_vp_agent, calc_dose_back)
                    _opt_b_text = f"{sel_vp_agent} {calc_dose_back:g} {unit_str} ({num_inp_rate_val} mL/hr)"
                    c_bp1, c_bp2 = st.columns(2)
                    with c_bp1:
                        st.button("Apply → Pre-Adj", key="btn_apply_ino_b_pre", on_click=_apply_ino_to_field, args=("txt_plan_ino_init_dose", _opt_b_text))
                    with c_bp2:
                        st.button("Apply → Post-Adj", key="btn_apply_ino_b_post", on_click=_apply_ino_to_field, args=("txt_plan_ino_final_dose", _opt_b_text))
                else:
                    st.caption("Enter pump rate (and weight if weight-based) to calculate dose.")

            st.markdown("#### 📊 Pre- and Post-Adjustment Hemodynamic Parameters")
            st.caption("⚡ Leave at 0 if not recorded (no default fake vitals). Use the Apply buttons above to populate Dose & Rate automatically.")

            c_pre, c_post = st.columns(2)
            with c_pre:
                st.markdown("**1️⃣ Pre-Adjustment Vitals & Hemodynamics**")
                c_p1, c_p2, c_p3 = st.columns(3)
                with c_p1:
                    num_ino_pre_sbp = st.number_input("Pre SBP (mmHg)", min_value=0, max_value=300, value=0, step=1, key="num_ino_pre_sbp")
                with c_p2:
                    num_ino_pre_dbp = st.number_input("Pre DBP (mmHg)", min_value=0, max_value=200, value=0, step=1, key="num_ino_pre_dbp")
                with c_p3:
                    num_ino_pre_hr = st.number_input("Pre HR (bpm)", min_value=0, max_value=250, value=0, step=1, key="num_ino_pre_hr")

                calc_pre_map = round(num_ino_pre_dbp + (num_ino_pre_sbp - num_ino_pre_dbp) / 3.0, 1) if (num_ino_pre_sbp > 0 and num_ino_pre_dbp > 0) else None
                calc_pre_si = round(num_ino_pre_hr / num_ino_pre_sbp, 2) if (num_ino_pre_hr > 0 and num_ino_pre_sbp > 0) else None
                st.caption(
                    f"⚡ Pre-MAP: **{f'{calc_pre_map} mmHg' if calc_pre_map is not None else '-'}** | "
                    f"Pre SI: **{calc_pre_si if calc_pre_si is not None else '-'}**"
                )
                txt_plan_ino_init_dose = st.text_input("Pre-Adjustment Dose & Rate", value="", key="txt_plan_ino_init_dose", placeholder="Click 'Apply → Pre-Adj' above or type dose & rate")

            with c_post:
                st.markdown("**2️⃣ Post-Adjustment Vitals & Hemodynamics**")
                c_po1, c_po2, c_po3 = st.columns(3)
                with c_po1:
                    num_ino_post_sbp = st.number_input("Post SBP (mmHg)", min_value=0, max_value=300, value=0, step=1, key="num_ino_post_sbp")
                with c_po2:
                    num_ino_post_dbp = st.number_input("Post DBP (mmHg)", min_value=0, max_value=200, value=0, step=1, key="num_ino_post_dbp")
                with c_po3:
                    num_ino_post_hr = st.number_input("Post HR (bpm)", min_value=0, max_value=250, value=0, step=1, key="num_ino_post_hr")

                calc_post_map = round(num_ino_post_dbp + (num_ino_post_sbp - num_ino_post_dbp) / 3.0, 1) if (num_ino_post_sbp > 0 and num_ino_post_dbp > 0) else None
                calc_post_si = round(num_ino_post_hr / num_ino_post_sbp, 2) if (num_ino_post_hr > 0 and num_ino_post_sbp > 0) else None
                st.caption(
                    f"⚡ Post-MAP: **{f'{calc_post_map} mmHg' if calc_post_map is not None else '-'}** | "
                    f"Post SI: **{calc_post_si if calc_post_si is not None else '-'}**"
                )
                txt_plan_ino_final_dose = st.text_input("Post-Adjustment Dose & Rate", value="", key="txt_plan_ino_final_dose", placeholder="Click 'Apply → Post-Adj' above or type dose & rate")

            st.markdown("#### 📊 Auto-Calculated Pre vs Post Hemodynamic Comparison Table")
            delta_map = round(calc_post_map - calc_pre_map, 1) if (calc_pre_map is not None and calc_post_map is not None) else None
            delta_si = round(calc_post_si - calc_pre_si, 2) if (calc_pre_si is not None and calc_post_si is not None) else None
            delta_sbp = (num_ino_post_sbp - num_ino_pre_sbp) if (num_ino_pre_sbp > 0 and num_ino_post_sbp > 0) else None
            delta_dbp = (num_ino_post_dbp - num_ino_pre_dbp) if (num_ino_pre_dbp > 0 and num_ino_post_dbp > 0) else None
            delta_hr = (num_ino_post_hr - num_ino_pre_hr) if (num_ino_pre_hr > 0 and num_ino_post_hr > 0) else None

            if pd is not None:
                df_ino_table = pd.DataFrame([
                    {"Parameter": "Systolic BP (mmHg)", "Pre-Adjustment": f"{num_ino_pre_sbp} mmHg" if num_ino_pre_sbp > 0 else "-", "Post-Adjustment": f"{num_ino_post_sbp} mmHg" if num_ino_post_sbp > 0 else "-", "Change (Δ)": f"{delta_sbp:+g} mmHg" if delta_sbp is not None else "-"},
                    {"Parameter": "Diastolic BP (mmHg)", "Pre-Adjustment": f"{num_ino_pre_dbp} mmHg" if num_ino_pre_dbp > 0 else "-", "Post-Adjustment": f"{num_ino_post_dbp} mmHg" if num_ino_post_dbp > 0 else "-", "Change (Δ)": f"{delta_dbp:+g} mmHg" if delta_dbp is not None else "-"},
                    {"Parameter": "Mean Arterial Pressure (MAP)", "Pre-Adjustment": f"{calc_pre_map} mmHg" if calc_pre_map is not None else "-", "Post-Adjustment": f"{calc_post_map} mmHg" if calc_post_map is not None else "-", "Change (Δ)": f"{delta_map:+g} mmHg" if delta_map is not None else "-"},
                    {"Parameter": "Heart Rate (bpm)", "Pre-Adjustment": f"{num_ino_pre_hr} bpm" if num_ino_pre_hr > 0 else "-", "Post-Adjustment": f"{num_ino_post_hr} bpm" if num_ino_post_hr > 0 else "-", "Change (Δ)": f"{delta_hr:+g} bpm" if delta_hr is not None else "-"},
                    {"Parameter": "Shock Index (HR / SBP)", "Pre-Adjustment": f"{calc_pre_si}" if calc_pre_si is not None else "-", "Post-Adjustment": f"{calc_post_si}" if calc_post_si is not None else "-", "Change (Δ)": (f"{delta_si:+g}" if delta_si != 0 else "Unchanged") if delta_si is not None else "-"},
                    {"Parameter": "Inotrope Dose & Rate", "Pre-Adjustment": txt_plan_ino_init_dose or "-", "Post-Adjustment": txt_plan_ino_final_dose or "-", "Change (Δ)": sel_plan_ino_action}
                ])
                st.table(df_ino_table)

            c_m1, c_m2, c_m3, c_m4 = st.columns(4)
            with c_m1:
                st.metric("Post-MAP", f"{calc_post_map} mmHg" if calc_post_map is not None else "-", delta=f"{delta_map:+g} mmHg" if delta_map is not None else None)
            with c_m2:
                st.metric("Post DBP", f"{num_ino_post_dbp} mmHg" if num_ino_post_dbp > 0 else "-", delta=f"{delta_dbp:+g} mmHg" if delta_dbp is not None else None)
            with c_m3:
                st.metric("Post SI", f"{calc_post_si}" if calc_post_si is not None else "-", delta=(f"{delta_si:+g}" if delta_si != 0 else "Unchanged") if delta_si is not None else None)
            with c_m4:
                st.metric("Post HR", f"{num_ino_post_hr} bpm" if num_ino_post_hr > 0 else "-", delta=f"{delta_hr:+g} bpm" if delta_hr is not None else None)

        st.markdown("---")

        # Respiratory Management & Oxygen Therapy
        st.subheader("🫁 Respiratory & Oxygenation Management")
        
        st.markdown("#### 🩺 Nursing & Position Care")
        c_p1, c_p2, c_p3 = st.columns(3)
        with c_p1:
            chk_prop_up = st.checkbox("Prop Up Patient 45 Degrees", value=True, key="chk_prop_up")
        with c_p2:
            chk_supp_cphysio = st.checkbox("Chest Physiotherapy", value=True, key="chk_supp_cphysio")
        with c_p3:
            chk_supp_deepbreath = st.checkbox("Deep Breathing Exercise", value=False, key="chk_supp_deepbreath")

        st.markdown("---")

        oxygen_required = st.radio(
            "Does patient require oxygen support?",
            ["No", "Yes"],
            horizontal=True,
            key="sel_resp_oxygen_required"
        )

        if oxygen_required == "No":
            st.info("💡 **Room Air**: Patient is currently on Room Air (no active oxygen support required).")
        else:
            with st.expander(
                "Oxygen Support & ABG Assessment",
                expanded=True
            ):

                st.caption(
                    "Previous oxygen setting → Oxygen support action → "
                    "Current/planned setting → Oxygenation trend"
                )

                c_bar1, c_bar2 = st.columns(2)
                with c_bar1:
                    barometric = st.number_input(
                        "Atmospheric pressure (mmHg)",
                        min_value=500.0,
                        max_value=800.0,
                        value=760.0,
                        step=1.0,
                        key="resp_barometric"
                    )
                with c_bar2:
                    rq = st.number_input(
                        "Respiratory quotient (RQ)",
                        min_value=0.6,
                        max_value=1.2,
                        value=0.8,
                        step=0.05,
                        key="resp_rq"
                    )

                respiratory_results = {}

                for title, prefix in (
                    ("Previous", "resp_prev"),
                    ("Current / planned", "resp_curr")
                ):

                    with st.container(border=True):

                        st.markdown(f"### {title} oxygen setting")

                        col_m1, col_m2 = st.columns(2)
                        with col_m1:
                            modality = st.selectbox(
                                f"{title} oxygen support",
                                [
                                    "Not recorded",
                                    "RA (Room air)",
                                    "NPO (Nasal prongs)",
                                    "Nasal cannula",
                                    "Simple mask",
                                    "HFM",
                                    "VMO",
                                    "Venturi mask",
                                    "Non-rebreather mask",
                                    "HFNC",
                                    "NIV",
                                    "Intubated",
                                    "Other"
                                ],
                                key=f"{prefix}_modality"
                            )
                        with col_m2:
                            fio2 = st.number_input(
                                f"{title} FiO2 (%)",
                                min_value=0,
                                max_value=100,
                                value=0,
                                step=1,
                                key=f"{prefix}_fio2"
                            )

                        col_p1, col_p2 = st.columns(2)
                        with col_p1:
                            pao2 = st.number_input(
                                f"{title} PaO2 (mmHg)",
                                min_value=0.0,
                                max_value=800.0,
                                value=0.0,
                                step=1.0,
                                key=f"{prefix}_pao2"
                            )
                        with col_p2:
                            paco2 = st.number_input(
                                f"{title} PaCO2 (mmHg)",
                                min_value=0.0,
                                max_value=200.0,
                                value=0.0,
                                step=1.0,
                                key=f"{prefix}_paco2"
                            )

                        result = {
                            "pf": None,
                            "pao_alv": None,
                            "aa": None
                        }

                        valid_fio2 = 21 <= fio2 <= 100

                        if modality == "RA (Room air)" and fio2 != 21:
                            st.warning(
                                "Room air requires FiO2 21%."
                            )
                            valid_fio2 = False

                        if fio2 > 0 and fio2 < 21:
                            st.warning(
                                "Verify FiO2: value below 21%."
                            )

                        if valid_fio2 and pao2 > 0:
                            result["pf"] = pao2 / (fio2 / 100.0)

                        if valid_fio2 and paco2 > 0:
                            result["pao_alv"] = (
                                (fio2 / 100.0) * (barometric - 47.0)
                                - paco2 / rq
                            )

                            if pao2 > 0:
                                result["aa"] = (
                                    result["pao_alv"] - pao2
                                )

                        st.markdown("**Calculated oxygenation**")
                        c_cal1, c_cal2, c_cal3 = st.columns(3)

                        with c_cal1:
                            val_pf = result["pf"]
                            st.metric("P/F ratio", f"{val_pf:.1f}" if val_pf is not None else "Not calculated")
                        with c_cal2:
                            val_pao = result["pao_alv"]
                            st.metric("Alveolar PO2", f"{val_pao:.1f} mmHg" if val_pao is not None else "Not calculated")
                        with c_cal3:
                            val_aa = result["aa"]
                            st.metric("A-a gradient", f"{val_aa:.1f} mmHg" if val_aa is not None else "Not calculated")

                        respiratory_results[title] = result

                    # ==================================
                    # OXYGEN ACTION BETWEEN ASSESSMENTS
                    # ==================================

                    if title == "Previous":

                        st.markdown(
                            "### Decide Next Oxygen Support"
                        )

                        sel_oxygen_action = st.selectbox(
                            "Oxygen Support Action",
                            [
                                "None",
                                "Initiate",
                                "Maintain",
                                "Escalate",
                                "Wean",
                                "Stop"
                            ],
                            index=None,
                            placeholder="Select action",
                            key="sel_resp_oxygen_action"
                        )

                        chk_prop_up_45 = st.checkbox(
                            "Prop up patient (45°)",
                            value=False,
                            key="chk_resp_propup_45"
                        )

                        if (
                            sel_oxygen_action
                            and sel_oxygen_action != "None"
                        ):

                            txt_o2_target = st.text_input(
                                "Target SpO₂ / Oxygenation Aim",
                                key="txt_resp_o2_target"
                            )

                            txt_o2_remarks = st.text_area(
                                "Oxygen Escalation / Weaning Remarks",
                                key="txt_resp_o2_remarks"
                            )

                # ======================================
                # RESPIRATORY TREND TABLE
                # ======================================

                st.markdown(
                    "### 📊 Respiratory Oxygenation Trend"
                )

                prev = respiratory_results["Previous"]
                curr = respiratory_results["Current / planned"]

                def format_resp_value(value):
                    if value is None or value == 0 or value == 0.0:
                        return "-"
                    return f"{value:.1f}"

                prev_m = st.session_state.get("resp_prev_modality", "Not recorded")
                curr_m = st.session_state.get("resp_curr_modality", "Not recorded")

                prev_f = st.session_state.get("resp_prev_fio2", 0)
                curr_f = st.session_state.get("resp_curr_fio2", 0)

                prev_p = st.session_state.get("resp_prev_pao2", 0.0)
                curr_p = st.session_state.get("resp_curr_pao2", 0.0)

                prev_c = st.session_state.get("resp_prev_paco2", 0.0)
                curr_c = st.session_state.get("resp_curr_paco2", 0.0)

                o2_act = st.session_state.get("sel_resp_oxygen_action") or "-"
                o2_aim = st.session_state.get("txt_resp_o2_target") or "-"

                trend_data = {
                    "Parameter": [
                        "Oxygen Support Modality",
                        "FiO₂ (%)",
                        "PaO₂ (mmHg)",
                        "PaCO₂ (mmHg)",
                        "P/F Ratio",
                        "Alveolar PO₂ (mmHg)",
                        "A–a Gradient (mmHg)",
                        "Action / Target Aim"
                    ],
                    "Previous": [
                        prev_m if prev_m != "Not recorded" else "-",
                        f"{prev_f}%" if prev_f > 0 else "-",
                        f"{prev_p:.1f}" if prev_p > 0 else "-",
                        f"{prev_c:.1f}" if prev_c > 0 else "-",
                        format_resp_value(prev["pf"]),
                        format_resp_value(prev["pao_alv"]),
                        format_resp_value(prev["aa"]),
                        "-"
                    ],
                    "Current / Planned": [
                        curr_m if curr_m != "Not recorded" else "-",
                        f"{curr_f}%" if curr_f > 0 else "-",
                        f"{curr_p:.1f}" if curr_p > 0 else "-",
                        f"{curr_c:.1f}" if curr_c > 0 else "-",
                        format_resp_value(curr["pf"]),
                        format_resp_value(curr["pao_alv"]),
                        format_resp_value(curr["aa"]),
                        f"{o2_act} ({o2_aim})" if (o2_aim != "-" and o2_aim.strip()) else f"{o2_act}"
                    ]
                }

                st.dataframe(
                    trend_data,
                    hide_index=True,
                    use_container_width=True
                )

        st.markdown("---")

        # Nebulisations
        st.subheader("🌬️ Inpatient Nebulisation Therapy Orders")
        c_neb1, c_neb2 = st.columns(2)
        with c_neb1:
            chk_plan_comb_neb = st.checkbox("Neb Combivent (Ipratropium / Salbutamol)", key="chk_plan_comb_neb")
            if chk_plan_comb_neb:
                sel_plan_comb_freq = st.selectbox("Combivent Frequency", ["QID", "TDS", "BD", "4 hrly PRN"], key="sel_plan_comb_freq")
            chk_plan_salb_neb = st.checkbox("Neb Salbutamol 2.5mg", key="chk_plan_salb_neb")
            if chk_plan_salb_neb:
                sel_plan_salb_freq = st.selectbox("Salbutamol Frequency", ["QID", "TDS", "BD", "PRN STAT"], key="sel_plan_salb_freq")
            chk_plan_pulm_neb = st.checkbox("Neb Pulmicort (Budesonide)", key="chk_plan_pulm_neb")
            if chk_plan_pulm_neb:
                sel_plan_pulm_dose = st.selectbox("Pulmicort Dose & Frequency", ["0.5mg BD", "1mg BD", "0.5mg OD"], key="sel_plan_pulm_dose")
        with c_neb2:
            chk_plan_gtn_neb = st.checkbox("Neb GTN 5mg PRN (for APO/Ischemia)", key="chk_plan_gtn_neb")
            chk_plan_adren_neb = st.checkbox("Neb Adrenaline 1:1000 STAT (for Stridor/Upper Airway)", key="chk_plan_adren_neb")
            chk_plan_saline_neb = st.checkbox("Neb Hypertonic Saline 3% BD", key="chk_plan_saline_neb")

    # ==========================================
    # SUB-TAB C: DIET, NUTRITION, FLUIDS, ELECTROLYTES & DRAINAGE
    # ==========================================
    with tab_w3:
        st.subheader("💧 Section C: Diet, Nutrition, Fluids, Electrolytes, Drainage & RRT")

        # 1. NUTRITION & ENTERAL CALCULATOR
        st.markdown("### 🥗 1. Diet, Nutrition & Enteral Feeding")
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
            txt_nut_fluid = st.text_input("Fluid Target / Balance Goal", value=st.session_state.get("txt_nut_fluid", ""), key="txt_nut_fluid", placeholder="e.g. 1.5L / 24h or Restricted 1.2L")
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

        st.markdown("---")

        # Oral Allowed vs NBM Status
        st.markdown("#### 🍽️ Patient Oral Intake & Feeding Status")
        sel_kept_nbm = st.radio("Is patient kept NBM?", ["No", "Yes"], horizontal=True, key="sel_kept_nbm")
        st.session_state["sel_allow_oral"] = "No (Kept NBM / NPO)" if sel_kept_nbm == "Yes" else "Yes (Oral Diet Allowed)"

        if sel_kept_nbm == "Yes":
            col_nbm1, col_nbm2 = st.columns(2)
            with col_nbm1:
                sel_nbm_reason = st.selectbox(
                    "NBM / NPO Indication & Status:",
                    ["Kept NBM for Scan / Procedure / Operation", "NBM due to Acute Ileus / Bowel Obstruction", "NBM due to High Aspiration Risk / Dysphagia", "NBM on Total Parenteral Nutrition (TPN)", "NBM on Peripheral Parenteral Nutrition (PPN)"],
                    key="sel_nbm_reason"
                )
            with col_nbm2:
                txt_nbm_remarks = st.text_input("NBM / NPO Additional Notes", value=st.session_state.get("txt_nbm_remarks", ""), key="txt_nbm_remarks", placeholder="e.g. NBM since 00:00 for EGD / Colonoscopy")
        else:
            col_or1, col_or2 = st.columns(2)
            with col_or1:
                mult_oral_intake = st.multiselect(
                    "Oral Diet Selection:",
                    ["Clear fluid", "Nourishing fluid", "Soft diet", "Thickened paste", "Full feed"],
                    default=[],
                    key="mult_oral_intake"
                )
                num_oral_diet_vol = st.number_input("Oral / Enteral Feed Volume (mL/24h)", min_value=0, max_value=10000, value=int(st.session_state.get("num_oral_diet_vol", 0) or 0), step=50, key="num_oral_diet_vol")
            with col_or2:
                mult_special_diet = st.multiselect(
                    "Special Diet:",
                    ["Low salt", "DM diet", "Low PO4", "Low volume", "Lactose free"],
                    default=[],
                    key="mult_special_diet"
                )
                sel_swallowing_test = st.selectbox("Swallowing Test / ST Status", ["Pass (Oral Diet Allowed)", "Not Done", "Failed / NPO / Speech Therapy Referral"], key="sel_swallowing_test")

            # Tube Feeding (only shown when NOT kept NBM)
            chk_rt_feed = st.checkbox("Active RT / Tube Feeding (RGT / NGT / PEG)?", key="chk_rt_feed")
            if chk_rt_feed:
                c_rt1, c_rt2, c_rt3, c_rt4 = st.columns(4)
                with c_rt1:
                    sel_rt_freq = st.selectbox("RT Frequency", ["BD (2x/day)", "TDS (3x/day)", "QID (4x/day)", "6-hourly (4x/day)", "4-hourly (6x/day)", "Continuous (mL/hr)"], key="sel_rt_freq")
                with c_rt2:
                    num_rt_vol_per_feed = st.number_input("Volume (mL/feed or mL/hr)", min_value=0, max_value=5000, value=int(st.session_state.get("num_rt_vol_per_feed", 0) or 0), step=10, key="num_rt_vol_per_feed")
                _rt_mult_map = {"BD (2x/day)": 2, "TDS (3x/day)": 3, "QID (4x/day)": 4, "6-hourly (4x/day)": 4, "4-hourly (6x/day)": 6, "Continuous (mL/hr)": 24}
                _calc_rt_24h = int(num_rt_vol_per_feed * _rt_mult_map.get(sel_rt_freq, 1))
                st.session_state["num_rt_vol"] = _calc_rt_24h
                with c_rt3:
                    st.metric("Total RT 24h", f"{_calc_rt_24h} mL")
                with c_rt4:
                    sel_rt_type = st.selectbox("Feeding Formula / Type", ["Glucerna", "Nepro HP", "Nepro LP", "Jevity", "Ensure Gold", "Novasource", "Peptamen", "Nutren Fibre", "Blenderized Diet", "Other Formula"], key="sel_rt_type")
                txt_rt_schedule = st.text_input("RT Feeding Remarks / Rate", value="", key="txt_rt_schedule", placeholder="e.g. Flush 30 mL water pre/post feed")

            # Parenteral Nutrition (only shown when NOT kept NBM)
            chk_tpn_feed = st.checkbox("Active TPN / PPN (Parenteral Nutrition)?", key="chk_tpn_feed")
            if chk_tpn_feed:
                c_tp1, c_tp2, c_tp3 = st.columns(3)
                with c_tp1:
                    sel_tpn_type = st.selectbox("Parenteral Nutrition Type", ["Central TPN (via CVL/Permcath)", "Peripheral PPN"], key="sel_tpn_type")
                with c_tp2:
                    num_tpn_vol = st.number_input("TPN Volume (mL/24h)", min_value=0, max_value=4000, value=0, step=100, key="num_tpn_vol")
                with c_tp3:
                    txt_tpn_rate = st.text_input("Infusion Rate & Additives", value="", key="txt_tpn_rate", placeholder="e.g. 60 mL/hr over 24h, added Soluvit/Vitalipid")

            txt_custom_feeding = st.text_input("Special Feeding Orders / Custom Dietary Instructions", value="", key="txt_custom_feeding", placeholder="e.g. Fluid restriction 1.2L/day, Low Sodium <2g/day, Protein supplement 1 sachet BD")

        st.markdown("---")

        # 2. FLUID MANAGEMENT STRATEGY & IVD
        st.markdown("### 💧 2. Fluid Management Strategy & IVD")

        sel_iv_fluid_given = st.radio("Is IVD given?", ["No", "Yes"], horizontal=True, key="sel_iv_fluid_given")
        _ivd_types = ["Nil / None", "NS 0.9%", "Half Saline (0.45% Saline)", "1/4 Saline", "D5W", "D10W", "Sterofundin", "Plasmalyte", "Albumin 20%", "NSD5", "NSD10", "D5HS", "D5 1/4 Saline", "D10HS", "D10 1/4 Saline", "D20%"]

        if sel_iv_fluid_given == "Yes":
            chk_ivd_maint = st.checkbox("Maintenance IVD", key="chk_ivd_maint")
            if chk_ivd_maint:
                col_f1, col_f2 = st.columns(2)
                with col_f1:
                    txt_ivd_maint_ind = st.text_input("Maintenance Indication", value=st.session_state.get("txt_ivd_maint_ind", ""), key="txt_ivd_maint_ind", placeholder="e.g. NBM, poor oral intake, AKI")
                    sel_fluid_type = st.selectbox("Type of IV Fluid", _ivd_types, key="sel_fluid_type")
                with col_f2:
                    txt_ivd_regime = st.text_input("Regime / Infusion Rate", value=st.session_state.get("txt_ivd_regime", ""), key="txt_ivd_regime", placeholder="e.g. 80 mL/hr continuous")
                    num_ivd_vol_24h = st.number_input("Total 24h IVD Maintenance Volume (mL)", min_value=0, max_value=10000, value=int(st.session_state.get("num_ivd_vol_24h", 0) or 0), step=50, key="num_ivd_vol_24h")

            chk_ivd_bolus = st.checkbox("IVD Bolus Given?", key="chk_ivd_bolus")
            if chk_ivd_bolus:
                cb1, cb2, cb3 = st.columns(3)
                with cb1:
                    txt_ivd_bolus_ind = st.text_input("Bolus Indication", value=st.session_state.get("txt_ivd_bolus_ind", ""), key="txt_ivd_bolus_ind", placeholder="e.g. Hypotension, hypovolemia")
                with cb2:
                    sel_bolus_type = st.selectbox("Bolus Fluid Type", _ivd_types, key="sel_bolus_type")
                with cb3:
                    num_ivd_bolus_vol = st.number_input("Bolus Volume (mL)", min_value=0, max_value=5000, value=int(st.session_state.get("num_ivd_bolus_vol", 0) or 0), step=50, key="num_ivd_bolus_vol")

            ci1, ci2 = st.columns(2)
            with ci1:
                txt_target_intake = st.text_input("Target Intake (mL)", value=st.session_state.get("txt_target_intake", ""), key="txt_target_intake", placeholder="e.g. 1500 mL/24h")
            with ci2:
                txt_exact_intake = st.text_input("Exact Intake (mL)", value=st.session_state.get("txt_exact_intake", ""), key="txt_exact_intake", placeholder="e.g. 1250 mL/24h")

        else:
            sel_need_decongest = st.radio("Is patient needing decongestion?", ["Nil", "Yes"], horizontal=True, key="sel_need_decongest")
            if sel_need_decongest == "Yes":
                c_dec1, c_dec2 = st.columns(2)
                with c_dec1:
                    sel_decongest_strategy = st.selectbox(
                        "Decongestion Strategy",
                        ["Slow", "Rapid", "Decongest later when perfusion better"],
                        key="sel_decongest_strategy"
                    )
                    mult_decongest_method = st.multiselect(
                        "Method / Diuretics",
                        [
                            "IV Frusemide",
                            "Oral Frusemide",
                            "Spironolactone",
                            "Acetazolamide",
                            "Bumetanide",
                            "Ultrafiltration (UF)"
                        ],
                        default=[],
                        key="mult_decongest_method"
                    )
                with c_dec2:
                    txt_decongest_ind = st.text_input("Decongestion Indication", value=st.session_state.get("txt_decongest_ind", ""), key="txt_decongest_ind", placeholder="e.g. ADHF, pulmonary edema, venous congestion")
                    txt_urine_na = st.text_input("Urine Na (mmol/L) (if applicable)", value=st.session_state.get("txt_urine_na", ""), key="txt_urine_na", placeholder="e.g. 85 mmol/L (2h post IV Frusemide)")

        txt_so_fluid_balance_aim = st.text_input("Fluid Strategy & Balance Remarks", value=st.session_state.get("txt_so_fluid_balance_aim", ""), key="txt_so_fluid_balance_aim", placeholder="e.g. IV Frusemide 40mg BD, re-evaluate after 24h I/O")

        st.markdown("---")

        # 3. ELECTROLYTES SUPPLEMENTATION
        st.markdown("### 🧪 3. Electrolytes Reference Guide Table")
        st.table({
            "Electrolyte": ["Potassium (K+)", "Magnesium (Mg2+)", "Phosphate (PO4)", "Calcium (Ca2+)"],
            "High Risk Patient Target": ["4.0 – 4.5 mmol/L", "1.0 – 1.5 mmol/L", "0.8 – 1.5 mmol/L", "2.20 – 2.45 mmol/L"],
            "Usual Patient Target": ["3.5 – 5.0 mmol/L", "0.8 – 1.0 mmol/L", "0.8 – 1.5 mmol/L", "2.15 – 2.45 mmol/L"]
        })

        st.markdown("---")

        # 4. INVASIVE PROCEDURES & DRAINAGE CHART
        st.markdown("### 💉 4. Inpatient Invasive & Bedside Procedures")
        col_pr1, col_pr2 = st.columns(2)
        with col_pr1:
            chk_proc_pleural = st.checkbox("Pleural Tap / Intercostal Drain (ICD)", key="chk_proc_pleural")
            if chk_proc_pleural:
                sel_pleural_drain_type = st.selectbox("Pleural Drainage Type", ["Pigtail", "Modified pigtail (CVL)", "Chest tube (ICD)", "Diagnostic Pleural Tap Only"], key="sel_pleural_drain_type")
                c_p_in, c_p_out = st.columns(2)
                dt_pleural_in = c_p_in.date_input("Line In / Insertion Date", value=None, format="DD/MM/YYYY", key="dt_pleural_in")
                dt_pleural_out = c_p_out.date_input("Line Out / Removal Date", value=None, format="DD/MM/YYYY", key="dt_pleural_out")
                txt_pleural_remarks = st.text_input("Pleural Fluid Analysis & Drainage Remarks", value="", key="txt_pleural_remarks", placeholder="e.g. Exudative, Light's criteria met, 800 mL straw-colored fluid drained")

            chk_proc_pericardio = st.checkbox("Pericardiocentesis", key="chk_proc_pericardio")
            if chk_proc_pericardio:
                dt_pericardio = st.date_input("Procedure Date", value=None, format="DD/MM/YYYY", key="dt_pericardio")
                txt_pericardio_remarks = st.text_input("Pericardial Fluid Result & Remarks", value="", key="txt_pericardio_remarks", placeholder="e.g. 350 mL serosanguinous fluid drained, PCR TB negative")

            chk_proc_ascitic = st.checkbox("Peritoneal Drainage / Paracentesis", key="chk_proc_ascitic")
            if chk_proc_ascitic:
                c_ain, c_aout = st.columns(2)
                dt_ascitic_in = c_ain.date_input("Line In Date", value=None, format="DD/MM/YYYY", key="dt_ascitic_in")
                dt_ascitic_out = c_aout.date_input("Line Out Date", value=None, format="DD/MM/YYYY", key="dt_ascitic_out")
                txt_ascitic_remarks = st.text_input("Ascitic Drain Remarks / SAAG Result", value="", key="txt_ascitic_remarks", placeholder="e.g. SAAG > 1.1 g/dL, PMN < 250/uL")

        with col_pr2:
            chk_proc_lumbar = st.checkbox("Lumbar Puncture (LP)", key="chk_proc_lumbar")
            if chk_proc_lumbar:
                dt_lp = st.date_input("LP Procedure Date", value=None, format="DD/MM/YYYY", key="dt_lp")
                txt_lp_remarks = st.text_input("CSF Analysis Results", value="", key="txt_lp_remarks", placeholder="e.g. Clear CSF, opening pressure 14 cmH2O, protein 0.4 g/L")

            chk_proc_bmat = st.checkbox("Bone Marrow Aspiration & Trephine (BMAT)", key="chk_proc_bmat")
            if chk_proc_bmat:
                dt_bmat = st.date_input("BMAT Procedure Date", value=None, format="DD/MM/YYYY", key="dt_bmat")
                txt_bmat_remarks = st.text_input("BMAT Site & Result Remarks", value="", key="txt_bmat_remarks", placeholder="e.g. Right posterior superior iliac spine BMAT done")

            chk_proc_cvl = st.checkbox("Central Venous Line (CVL)", key="chk_proc_cvl")
            if chk_proc_cvl:
                c_cin, c_cout = st.columns(2)
                dt_cvl_in = c_cin.date_input("Line In Date", value=None, format="DD/MM/YYYY", key="dt_cvl_in")
                dt_cvl_out = c_cout.date_input("Line Out Date", value=None, format="DD/MM/YYYY", key="dt_cvl_out")
                txt_cvl_remarks = st.text_input("CVL Line Site & Remarks", value="", key="txt_cvl_remarks", placeholder="e.g. Right Internal Jugular CVL, line intact, no infection")

            chk_proc_plex = st.checkbox("Special Procedure: Plasma Exchange (PLEX)", key="chk_proc_plex")
            if chk_proc_plex:
                c_pl1, c_pl2 = st.columns(2)
                dt_plex_start = c_pl1.date_input("PLEX Start Date", value=None, format="DD/MM/YYYY", key="dt_plex_start")
                dt_plex_end = c_pl2.date_input("PLEX End / Last Date", value=None, format="DD/MM/YYYY", key="dt_plex_end")
                txt_plex_remarks = st.text_input("PLEX Indication, Cycles & Replacement Fluid", value=st.session_state.get("txt_plex_remarks", ""), key="txt_plex_remarks", placeholder="e.g. TTP / GBS, 5 cycles with FFP / Albumin 5%")

        chk_drainage = st.checkbox("Active Drainage / Aspirate Chart?", key="chk_drainage")
        if chk_drainage:
            c_dr_dt, c_dr1, c_dr2, c_dr3 = st.columns([1, 1.5, 1, 1.5])
            with c_dr_dt:
                dt_drainage_date = st.date_input("Drainage Date", value=None, format="DD/MM/YYYY", key="dt_drainage_date")
            with c_dr1:
                sel_drain_type = st.selectbox("Drainage Type", ["Chest Drain / Intercostal Drain (ICD)", "Peritoneal / Abdominal Drain", "Nasogastric (NG) Aspirate", "Nephrostomy Drain", "Wound Drain / Jackson-Pratt", "Surgical Drain"], key="sel_drain_type")
            with c_dr2:
                num_drain_output = st.number_input("Drainage Output (mL/24h)", min_value=0, max_value=20000, value=0, key="num_drain_output")
            with c_dr3:
                sel_drain_appearance = st.selectbox("Drainage Appearance", ["Not Specified", "Serous", "Haemoserous", "Bloodstained", "Purulent", "Bilious", "Frank blood", "Milky", "Other"], key="sel_drain_appearance")
            txt_drain_remarks = st.text_area("Drainage / Aspirate Remarks", key="txt_drain_remarks", height=80)

        st.markdown("---")

        # 5. RENAL REPLACEMENT THERAPY SUPPORT
        st.markdown("### 🩸 5. Renal Replacement Therapy Support")
        sel_dialysis_needed = st.selectbox("Renal Replacement Therapy Support Required?", ["No", "Yes"], key="sel_dialysis_needed")

        if sel_dialysis_needed == "Yes":
            mult_rrt_indications = st.multiselect("Select RRT Indications:", ["For Ultrafiltration (UF)", "Acute Kidney Injury (AKI)", "End-Stage Renal Failure (ESRF)", "Refractory Hyperkalemia", "Severe Metabolic Acidosis", "Uremic Encephalopathy / Pericarditis", "Drug Overdose / Toxicity", "Special Circumstances"], default=[], key="mult_rrt_indications")
            
            c_rrt1, c_rrt2 = st.columns(2)
            with c_rrt1:
                sel_dialysis_mode = st.selectbox(
                    "RRT Mode",
                    [
                        "IHD (Intermittent Hemodialysis)",
                        "SLEDD-F / SLED (Sustained Low-Efficiency Diafiltration)",
                        "SCUF (Slow Continuous Ultrafiltration)",
                        "CRRT (CVVH / CVVHD / CVVHDF)",
                        "Special Circumstances: Hemoperfusion",
                        "Special Circumstances: Charcoal Hemoperfusion",
                        "Acute PD",
                        "PD Cycler",
                        "Continue own PD via Tenckhoff",
                        "Conservative / Non-Dialysis"
                    ],
                    key="sel_dialysis_mode"
                )
                sel_vascatheter = st.selectbox("Vascular Access / Catheter Site", ["None / Not Applicable", "Right IJC", "Left IJC", "Right Femoral", "Left Femoral", "Cuffed Catheter (Permcath)", "AVF (AV Fistula)"], key="sel_vascatheter")
                c_lin1, c_lin2 = st.columns(2)
                with c_lin1:
                    dt_line_in = st.date_input("Line / Catheter Insertion Date", value=None, format="DD/MM/YYYY", key="dt_line_in")
                with c_lin2:
                    dt_line_out = st.date_input("Line / Catheter Removal Date", value=None, format="DD/MM/YYYY", key="dt_line_out")
            
            with c_rrt2:
                c_hd1, c_hd2 = st.columns(2)
                with c_hd1:
                    dt_hd_start = st.date_input("HD / Dialysis Start Date", value=None, format="DD/MM/YYYY", key="dt_hd_start")
                with c_hd2:
                    dt_hd_complete = st.date_input("HD / Dialysis Complete Date", value=None, format="DD/MM/YYYY", key="dt_hd_complete")

                c_uf1, c_uf2 = st.columns(2)
                with c_uf1:
                    dt_dialysis = st.date_input("Dialysis / UF Date", value=None, format="DD/MM/YYYY", key="dt_dialysis")
                with c_uf2:
                    num_dialysis_uf = st.number_input("Target Ultrafiltration (UF) (mL)", min_value=0, max_value=10000, value=0, step=100, key="num_dialysis_uf")

                sel_renal_recovery = st.selectbox("Renal Recovery Status", ["Full Recovery", "Partial Recovery", "No Recovery / Dialysis Dependent", "Pending Assessment"], key="sel_renal_recovery")

            txt_sec10_others = st.text_input("Dialysis Remarks / Additional RRT Notes", value="", key="txt_sec10_others", placeholder="e.g. Right Femoral Mahurkar catheter, 4 hours session, UF target 2.0L")

        st.markdown("---")

        # 6. FLUID INPUT / OUTPUT CHART & ACCUMULATIVE BALANCE FLOWSHEET
        st.markdown("### 📊 6. Fluid Input / Output Chart and Accumulative Fluid Balance")
        st.caption("⚡ Values entered in Nutrition, IVD, Drainage, Dialysis, and Urine Output are auto-retrieved live — only enter extra items like oral drinking, fluid creep, bowel, or insensible loss:")

        _is_nbm_now = st.session_state.get("sel_kept_nbm", "No") == "Yes"
        _ivd_yes = st.session_state.get("sel_iv_fluid_given", "No") == "Yes"
        auto_ivd_maint_in = int(st.session_state.get("num_ivd_vol_24h", 0) or 0) if (_ivd_yes and st.session_state.get("chk_ivd_maint", False)) else 0
        auto_ivd_bolus_in = int(st.session_state.get("num_ivd_bolus_vol", 0) or 0) if (_ivd_yes and st.session_state.get("chk_ivd_bolus", False)) else 0
        auto_rt_in = int(st.session_state.get("num_rt_vol", 0) or 0) if (not _is_nbm_now and st.session_state.get("chk_rt_feed", False)) else 0
        auto_oral_feed_in = int(st.session_state.get("num_oral_diet_vol", 0) or 0) if (not _is_nbm_now) else 0
        auto_tpn_in = int(st.session_state.get("num_tpn_vol", 0) or 0) if (not _is_nbm_now and st.session_state.get("chk_tpn_feed", False)) else 0

        uo_txt = str(st.session_state.get("txt_uo", "")).strip()
        auto_urine_out = 0
        if uo_txt:
            _uo_24h_match = re.search(r'(\d+)\s*(?:mL|ml)?\s*/\s*24\s*h', uo_txt)
            if _uo_24h_match:
                auto_urine_out = int(_uo_24h_match.group(1))
            else:
                _uo_digits = re.findall(r'\d+', uo_txt)
                if _uo_digits:
                    auto_urine_out = int(_uo_digits[0])

        auto_drain_out = int(st.session_state.get("num_drain_output", 0) or 0) if st.session_state.get("chk_drainage", False) else 0
        auto_uf_out = int(st.session_state.get("num_dialysis_uf", 0) or 0) if st.session_state.get("sel_dialysis_needed", "No") == "Yes" else 0

        c_io_in, c_io_out = st.columns(2)
        with c_io_in:
            st.markdown("**📥 Today's FLUID INPUTS (mL)**")
            st.caption(
                f"Auto-retrieved — IVD Maint: **{auto_ivd_maint_in} mL** | IVD Bolus: **{auto_ivd_bolus_in} mL** | "
                f"RT Feed: **{auto_rt_in} mL** | Oral/Enteral Feed: **{auto_oral_feed_in} mL** | TPN/PPN: **{auto_tpn_in} mL**"
            )
            io_in_oral_extra = st.number_input("Additional Oral Drinking Intake (mL)", min_value=0, max_value=20000, value=0, step=50, key="num_io_in_oral_extra")
            io_in_creep = st.number_input("Fluid Creep (IV Meds / Flushes) (mL)", min_value=0, max_value=20000, value=0, step=50, key="num_io_in_creep")
            calc_total_input = auto_ivd_maint_in + auto_ivd_bolus_in + auto_rt_in + auto_oral_feed_in + auto_tpn_in + io_in_oral_extra + io_in_creep
            st.metric("TOTAL 24h INPUT", f"{calc_total_input} mL")

        with c_io_out:
            st.markdown("**📤 Today's FLUID OUTPUTS (mL)**")
            st.caption(
                f"Auto-retrieved — Urine (from U/O): **{auto_urine_out} mL** | Dialysis UF: **{auto_uf_out} mL** | Drainage: **{auto_drain_out} mL**"
            )
            io_out_bowel = st.number_input("Bowel / Stool Output (mL)", min_value=0, max_value=20000, value=0, step=50, key="num_io_out_bowel")
            io_out_insensible = st.number_input("Insensible Loss (mL)", min_value=0, max_value=20000, value=0, step=50, key="num_io_out_insensible")
            io_out_other = st.number_input("Other Output (Vomitus / Blood / Misc) (mL)", min_value=0, max_value=20000, value=0, step=50, key="num_io_out_other")
            calc_total_output = auto_urine_out + auto_uf_out + auto_drain_out + io_out_bowel + io_out_insensible + io_out_other
            st.metric("TOTAL 24h OUTPUT", f"{calc_total_output} mL")

        st.markdown("---")
        c_fb1, c_fb2, c_fb3 = st.columns(3)
        calc_net_balance = calc_total_input - calc_total_output
        fb_badge = f"+{calc_net_balance} mL (Positive)" if calc_net_balance > 0 else (f"{calc_net_balance} mL (Negative)" if calc_net_balance < 0 else "0 mL (Neutral)")
        with c_fb1:
            st.metric("Net 24h Fluid Balance", f"{calc_net_balance:+g} mL", delta=fb_badge)
        with c_fb2:
            txt_target_fb = st.text_input("Target Fluid Balance Goal", value=st.session_state.get("txt_nut_fluid", ""), key="txt_target_fb", placeholder="e.g. Aim Negative -500 mL/24h")

        # Auto-calculated multi-date flowsheet storage (no duplicate typing!)
        flowsheet_entries = st.session_state.setdefault("fluid_flowsheet_entries", {})
        _active_fl_dt = st.date_input("Flowsheet Date (to log today's totals)", value=datetime.date.today(), format="DD/MM/YYYY", key="dt_fluid_intake_flowsheet")
        _active_fl_key = _active_fl_dt.strftime("%Y-%m-%d") if _active_fl_dt and hasattr(_active_fl_dt, "strftime") else None

        c_sv1, c_sv2 = st.columns([2, 1])
        with c_sv1:
            if _active_fl_key:
                _fl_label = _active_fl_dt.strftime("%d/%m/%Y")
                if st.button(f"💾 Save / Update {_fl_label} into Flowsheet", key="btn_save_fluid_flowsheet"):
                    flowsheet_entries[_active_fl_key] = {
                        "input": calc_total_input,
                        "output": calc_total_output,
                    }
                    st.success(f"Saved {_fl_label}: Input {calc_total_input} mL | Output {calc_total_output} mL | Net {calc_net_balance:+g} mL")
            else:
                st.caption("Select **Fluid Intake Date** in Section C2 above to save today's totals into the serial flowsheet.")
        with c_sv2:
            if flowsheet_entries and st.button("🗑️ Clear Flowsheet", key="btn_clear_fluid_flowsheet"):
                st.session_state["fluid_flowsheet_entries"] = {}
                st.rerun()

        # Build sorted flowsheet including live preview for active date
        _display_entries = dict(flowsheet_entries)
        if _active_fl_key and (calc_total_input > 0 or calc_total_output > 0):
            _display_entries[_active_fl_key] = {"input": calc_total_input, "output": calc_total_output}

        _sorted_dates = sorted(_display_entries.keys())
        _running_cum = 0
        _table_cols = {}
        _chart_dates, _chart_in, _chart_out, _chart_cum = [], [], [], []
        for _dk in _sorted_dates:
            _row = _display_entries[_dk]
            _inp = int(_row.get("input", 0))
            _out = int(_row.get("output", 0))
            _net = _inp - _out
            _running_cum += _net
            try:
                _dlbl = datetime.date.fromisoformat(_dk).strftime("%d/%m")
            except ValueError:
                _dlbl = _dk
            _table_cols[_dlbl] = [f"{_inp} mL", f"{_out} mL", f"{_net:+g} mL", f"{_running_cum:+g} mL"]
            _chart_dates.append(_dlbl)
            _chart_in.append(_inp)
            _chart_out.append(_out)
            _chart_cum.append(_running_cum)

        with c_fb3:
            st.metric("Accumulative Balance", f"{_running_cum:+g} mL" if _sorted_dates else f"{calc_net_balance:+g} mL")
        st.session_state["num_io_cum_balance"] = _running_cum if _sorted_dates else calc_net_balance

        st.markdown("#### 📈 Serial Fluid Flowsheet & Cumulative Chart")
        if _sorted_dates and pd is not None:
            _tbl_data = {
                "Parameter": [
                    "Total Fluid Input (mL)",
                    "Total Fluid Output (mL)",
                    "Net 24h Fluid Balance (mL)",
                    "Accumulative Balance (mL)"
                ]
            }
            _tbl_data.update(_table_cols)
            df_io_flowsheet = pd.DataFrame(_tbl_data).set_index("Parameter")
            st.table(df_io_flowsheet)

            df_io_chart_data = pd.DataFrame({
                "Date": _chart_dates,
                "Total Input (mL)": _chart_in,
                "Total Output (mL)": _chart_out,
                "Accumulative Balance (mL)": _chart_cum
            }).set_index("Date")
            st.bar_chart(df_io_chart_data, height=220)
        else:
            st.info("No flowsheet entries yet — enter Fluid Intake Date and fluid values above to populate the table automatically.")


    with tab_w4:
        st.subheader("⚙️ Section D: Glycemic Management, Nursing Care & Direction of Care")

        # 1. GLYCEMIC MANAGEMENT & DXT TOP-UP CHART
        st.markdown("### 🩸 1. Glucose Monitoring & Glycemic Management")
        c_dm1, c_dm2 = st.columns(2)
        with c_dm1:
            txt_so_dxt_target = st.text_input("Target DXT Range (mmol/L)", value="", key="txt_so_dxt_target", placeholder="e.g. 4.0 - 10.0 mmol/L")
            sel_dxt_freq = st.selectbox("DXT Monitoring Frequency", ["OFF", "QID", "TDS", "BD", "OD", "4 hrly", "2 hrly", "1 hrly", "As per protocol"], key="sel_dxt_freq")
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

        # DXT TOP-UP CHART
        st.markdown("#### 💉 DXT Top-Up Chart")
        sel_rapid_insulin = st.selectbox("Insulin Type", ["SC Actrapid", "SC Novorapid"], key="sel_dxt_insulin")
        sel_dxt_chart = st.selectbox("Chart Type", ["Chart 1", "Chart 2", "Custom"], key="sel_dxt_chart")
        if sel_dxt_chart == "Chart 1":
            st.caption("Chart 1: 8-12 mmol/L (0u) | 12.1-16 (6u) | 16.1-20 (8u) | 20.1-24 (10u) | >24 (Inform MO)")
        elif sel_dxt_chart == "Chart 2":
            st.caption("Chart 2: 8-14 mmol/L (4u) | 14.1-20 (6u) | 20.1-24 (8u) | >24 (Inform MO)")
        else:
            txt_dxt_custom = st.text_area("Custom DXT Top-Up Scale Details", value="", key="txt_dxt_custom")

        st.markdown("---")

        # 2. NURSING CARE & GENERAL WARD ORDERS
        st.markdown("### 🩺 2. Nursing Care & General Ward Orders")
        chk_so_vte = st.checkbox("VTE Prophylaxis Ordered", value=False, key="chk_so_vte")
        so_vte_detail = st.text_input("VTE Prophylaxis Details", value="", key="sel_so_vte_detail", placeholder="e.g. LMWH 5000u BD / SC Enoxaparin 40mg OD")
        chk_supp_lphysio = st.checkbox("Limb Physiotherapy / Early Mobilisation", value=False, key="chk_supp_lphysio")
        chk_supp_restbed = st.checkbox("Rest in Bed / Position Changes", value=False, key="chk_supp_restbed")

        st.markdown("---")

        # 3. FAMILY COMMUNICATION, RESUSCITATION DIRECTIVE & DIRECTION OF CARE
        st.markdown("### 💬 3. Family Communication, Resuscitation Directive & Direction of Care")

        resus_code_selected = st.selectbox(
            "Resuscitation Directive / Ceiling of Care",
            ["Full Code", "DNI (Do Not Intubate)", "Comfort Care"],
            key="sel_resus_recommendation"
        )

        if resus_code_selected in ["DNI (Do Not Intubate)", "Comfort Care"]:
            st.markdown("**Allowed Supportive Interventions & Escalation Ceiling (DNI / Comfort Care):**")
            mult_dni_allowed_interventions = st.multiselect(
                "Select Allowed Interventions:",
                [
                    "Highest NIV",
                    "Highest HFM",
                    "Highest HFNC",
                    "Antibiotic Escalation",
                    "Dialysis Support",
                    "Bedside Intervention",
                    "IVD",
                    "RT Feeding",
                    "Inotropic Support",
                    "Opioids Usage",
                    "Palliative Referral",
                    "Remarks"
                ],
                default=[],
                key="mult_dni_allowed_interventions"
            )
            if "Remarks" in mult_dni_allowed_interventions:
                txt_dni_remarks = st.text_input(
                    "Ceiling of Care Remarks",
                    value=st.session_state.get("txt_dni_remarks", ""),
                    key="txt_dni_remarks",
                    placeholder="Specify any additional ceiling of care limitations or instructions..."
                )

        c_res_a, c_res_b = st.columns(2)
        with c_res_a:
            txt_family_expectation = st.text_area(
                "Family Expectation & Concerns",
                value=st.session_state.get("txt_family_expectation", ""),
                key="txt_family_expectation",
                height=80,
                placeholder="Record family expectations, goals of care discussion, and concerns..."
            )
            txt_pt_advance_directive = st.text_area(
                "Patient Advance Directive & Wishes",
                value=st.session_state.get("txt_pt_advance_directive", ""),
                key="txt_pt_advance_directive",
                height=80,
                placeholder="Record patient's previously stated advance directive, wishes, or preferences..."
            )
        with c_res_b:
            txt_advance_care_plan = st.text_area(
                "Advance Care Plan",
                value=st.session_state.get("txt_advance_care_plan", ""),
                key="txt_advance_care_plan",
                height=80,
                placeholder="Record documented Advance Care Plan (ACP) details, surrogate decision maker, etc..."
            )
            txt_med_final_decision = st.text_area(
                "Medical Team Final Decision / Directive",
                value=st.session_state.get("txt_med_final_decision", ""),
                key="txt_med_final_decision",
                height=80,
                placeholder="Record medical team's final resuscitation directive and clinical decision..."
            )

        txt_resus_discussion = st.text_area(
            "Direction of Care & Discussion Notes",
            value=st.session_state.get("txt_resus_discussion", ""),
            key="txt_resus_discussion",
            height=80,
            placeholder="e.g. Discussed with family regarding prognosis and ceiling of care..."
        )

    with tab_w5:
        st.subheader("📅 Section E: Ward Progress Notes & Planned Ix/Mx")

        col_plan_a, col_plan_b = st.columns(2)
        with col_plan_a:
            st.markdown("**🧪 Planned Repeat Laboratory Investigations**")
            dt_plan_ix_date_1 = st.date_input("Target Date for Repeat Labs #1", value=None, format="DD/MM/YYYY", key="dt_plan_ix_date_1")
            mult_plan_ix_1 = st.multiselect("Select Labs to Repeat #1", ["FBC", "RP (Urea / Creat / Electrolytes)", "Calcium", "Magnesium", "Phosphate", "Coagulation Profile (PT/aPTT/INR)", "LFT", "ABG", "VBG", "Lactate", "CRP", "Blood C&S", "Urine C&S", "Sputum C&S"], key="mult_plan_ix_1")

            dt_plan_ix_date_2 = st.date_input("Target Date for Repeat Labs #2", value=None, format="DD/MM/YYYY", key="dt_plan_ix_date_2")
            mult_plan_ix_2 = st.multiselect("Select Labs to Repeat #2", ["FBC", "RP (Urea / Creat / Electrolytes)", "Calcium", "Magnesium", "Phosphate", "Coagulation Profile (PT/aPTT/INR)", "LFT", "ABG", "VBG", "Lactate", "CRP", "Blood C&S", "Urine C&S", "Sputum C&S"], key="mult_plan_ix_2")
            txt_plan_ix_special = st.text_input("Special Tests / Remarks", value="", key="txt_plan_ix_special", placeholder="e.g. Trop I, ProBNP, TFT, Serum Cortisol, ANA, C3/C4, RF")

        with col_plan_b:
            st.markdown("**🖼️ Planned Repeat Imaging**")
            dt_plan_img_date_1 = st.date_input("Target Date for Imaging #1", value=None, format="DD/MM/YYYY", key="dt_plan_img_date_1")
            mult_plan_img_1 = st.multiselect("Select Imaging to Obtain #1", ["CXR", "CT Brain", "CECT Thorax", "CECT TAP", "CTPA", "CECT Brain", "USG KUB", "USG Abdomen"], key="mult_plan_img_1")

            dt_plan_img_date_2 = st.date_input("Target Date for Imaging #2", value=None, format="DD/MM/YYYY", key="dt_plan_img_date_2")
            mult_plan_img_2 = st.multiselect("Select Imaging to Obtain #2", ["CXR", "CT Brain", "CECT Thorax", "CECT TAP", "CTPA", "CECT Brain", "USG KUB", "USG Abdomen"], key="mult_plan_img_2")
            txt_plan_img_remarks = st.text_input("Imaging Remarks / Urgency", value="", key="txt_plan_img_remarks", placeholder="e.g. Rule out pulmonary embolism, compare with prior CT")

        st.markdown("---")

        # 2. WARD ROUND CONFIRMED MEDICATIONS & ADJUSTMENTS
        st.markdown("### 💊 Ward Round Confirmed Medications")
        auto_inpatient_meds = _get_active_inpatient_meds_summary(st.session_state) or "Nil active inpatient medications recorded"
        st.info(f"📋 **Auto-Retrieved Active Inpatient Medications**: {auto_inpatient_meds}")
        st.session_state["txt_plan_meds"] = auto_inpatient_meds
        txt_med_adjust_remarks = st.text_input(
            "Remarks for Medication Adjustments",
            value=st.session_state.get("txt_med_adjust_remarks", ""),
            key="txt_med_adjust_remarks",
            placeholder="e.g. Dose adjusted for CrCl 35 mL/min, off IV Tazosin, start Oral Augmentin 625mg TDS"
        )

        st.markdown("---")

        # 3. DAILY MANAGEMENT TASKS
        col_m_task1, col_m_task2 = st.columns(2)
        with col_m_task1:
            txt_plan_passover = st.text_area("Passover On-Call Tasks", value="", key="txt_plan_passover", placeholder="e.g. Trace ABG at 22:00, check repeat K+ level after replacement")
            txt_plan_update = st.text_input("Specialist / Consultant Updates", value="", key="txt_plan_update", placeholder="e.g. Discussed with Dr. Carmen, agreed for trial off HFNC")
        with col_m_task2:
            txt_plan_stat = st.text_input("STAT Meds / Immediate Procedures", value="", key="txt_plan_stat", placeholder="e.g. STAT IV Frusemide 40mg, STAT IV KCL 20mmol")
            txt_plan_pm_scan = st.text_input("Afternoon Scans / Procedures", value="", key="txt_plan_pm_scan", placeholder="e.g. Afternoon bedside POCUS ECHO, trace CT Brain report")

        st.markdown("---")

        st.subheader("🫁 Ward Progress — Highest Oxygen Therapy & Weaning Milestone")
        st.caption("⚡ Used in EHR Discharge Summary & Referral Letter:")
        col_ho1, col_ho2 = st.columns(2)
        with col_ho1:
            sel_max_o2 = st.selectbox(
                "Highest Oxygen Mode",
                [
                    "Room Air",
                    "Nasal Cannula (NC)",
                    "Venturi Mask",
                    "High Flow Mask (HFM)",
                    "High Flow Nasal Cannula (HFNC)",
                    "Non-Invasive Ventilation (NIV / BiPAP / CPAP)",
                    "Mechanical Ventilation (ETT / Intubated)"
                ],
                key="sel_max_o2"
            )
            txt_max_fio2 = st.text_input("Highest FiO2 / Flow Rate", value=st.session_state.get("txt_max_fio2", ""), key="txt_max_fio2", placeholder="e.g. FiO2 60%, 50 L/min")
            txt_o2_other_setting = st.text_input("Other Settings (PEEP / IPAP / EPAP / Mode)", value=st.session_state.get("txt_o2_other_setting", ""), key="txt_o2_other_setting", placeholder="e.g. IPAP 12 / EPAP 6, PEEP 8")
            txt_o2_duration = st.text_input("Duration at Highest Oxygenation", value=st.session_state.get("txt_o2_duration", ""), key="txt_o2_duration", placeholder="e.g. 2 days, 24 hours")
            txt_o2_team = st.text_input("Under Which Team", value=st.session_state.get("txt_o2_team", ""), key="txt_o2_team", placeholder="e.g. AIM / ICU / Respiratory")

        with col_ho2:
            txt_o2_pre_abg = st.text_input("Pre-Weaning ABG", value=st.session_state.get("txt_o2_pre_abg", ""), key="txt_o2_pre_abg", placeholder="e.g. pH 7.36 / pCO2 45 / pO2 98 / HCO3 24 / Lac 1.4")
            txt_o2_post_abg = st.text_input("Post-Weaning ABG", value=st.session_state.get("txt_o2_post_abg", ""), key="txt_o2_post_abg", placeholder="e.g. pH 7.40 / pCO2 40 / pO2 85 / HCO3 24 / Lac 1.1")
            txt_o2_wean_to = st.text_input("Weaned To Mode / FiO2", value=st.session_state.get("txt_o2_wean_to", ""), key="txt_o2_wean_to", placeholder="e.g. NC 2L/min or Room Air")
            dt_o2_weaned = st.date_input("Weaned to RA When (Date)", value=None, format="DD/MM/YYYY", key="dt_o2_weaned")
            txt_o2_weaned_detail = st.text_input("Oxygen Weaning Details", value=st.session_state.get("txt_o2_weaned_detail", ""), key="txt_o2_weaned_detail", placeholder="e.g. Weaned to RA maintaining SpO2 > 95%")

        c_o2_c1, c_o2_c2 = st.columns(2)
        with c_o2_c1:
            sel_o2_conc = st.selectbox("Discharge with Oxygen Concentrator / Domiciliary O2?", ["No", "Yes"], key="sel_o2_conc")
        with c_o2_c2:
            if sel_o2_conc == "Yes":
                txt_o2_conc_dur = st.text_input("Concentrator Flow & Duration Details", value=st.session_state.get("txt_o2_conc_dur", ""), key="txt_o2_conc_dur", placeholder="e.g. NC 2L/min overnight, 16 hrs/day")

        st.markdown("---")

        st.subheader("💉 Ward Progress — Highest Inotropes / Vasopressor Milestone")
        _auto_ino_agents = ", ".join(st.session_state.get("mult_inotropes_ward", []) or [])
        c_hi1, c_hi2 = st.columns(2)
        with c_hi1:
            txt_high_ino_agents = st.text_input("Highest Inotrope / Vasopressor Agent(s)", value=st.session_state.get("txt_high_ino_agents", _auto_ino_agents), key="txt_high_ino_agents", placeholder="e.g. IV Noradrenaline, IV Vasopressin")
            txt_high_ino_dosages = st.text_input("Highest Dosages & Infusion Rates", value=st.session_state.get("txt_high_ino_dosages", ""), key="txt_high_ino_dosages", placeholder="e.g. Noradrenaline 0.25 mcg/kg/min (12 mL/hr)")
            txt_high_ino_duration = st.text_input("Duration on Inotropes / Vasopressors", value=st.session_state.get("txt_high_ino_duration", ""), key="txt_high_ino_duration", placeholder="e.g. 36 hours / 2 days")
            txt_high_ino_indication = st.text_input("Indication", value=st.session_state.get("txt_high_ino_indication", ""), key="txt_high_ino_indication", placeholder="e.g. Septic shock / Cardiogenic shock")
        with c_hi2:
            dt_ino_off_milestone = st.date_input("Off Inotropes When (Date)", value=None, format="DD/MM/YYYY", key="dt_ino_off_milestone")
            sel_ino_hct = st.selectbox("Any Hydrocortisone (HCT) Given?", ["No", "Yes"], key="sel_ino_hct")
            if sel_ino_hct == "Yes":
                txt_ino_hct_details = st.text_input("HCT Dose & Duration", value=st.session_state.get("txt_ino_hct_details", ""), key="txt_ino_hct_details", placeholder="e.g. IV Hydrocortisone 50mg QID for refractory shock")
            txt_ino_complications = st.text_input("Any Complications", value=st.session_state.get("txt_ino_complications", ""), key="txt_ino_complications", placeholder="e.g. None / Digital ischemia / Tachyarrhythmia / Extravasation")

        # Auto-retrieve live Pre & Post hemodynamic summary from Section 8
        _pre_sbp = st.session_state.get("num_ino_pre_sbp", 0) or 0
        _pre_dbp = st.session_state.get("num_ino_pre_dbp", 0) or 0
        _pre_hr = st.session_state.get("num_ino_pre_hr", 0) or 0
        _post_sbp = st.session_state.get("num_ino_post_sbp", 0) or 0
        _post_dbp = st.session_state.get("num_ino_post_dbp", 0) or 0
        _post_hr = st.session_state.get("num_ino_post_hr", 0) or 0

        _pre_auto_str = ""
        if _pre_sbp > 0 and _pre_dbp > 0:
            _p_map = round(_pre_dbp + (_pre_sbp - _pre_dbp) / 3.0, 1)
            _p_si = round(_pre_hr / _pre_sbp, 2) if _pre_hr > 0 else 0.0
            _p_dsi = round(_pre_hr / _pre_dbp, 2) if _pre_hr > 0 else 0.0
            _pre_auto_str = f"BP {_pre_sbp}/{_pre_dbp} (MAP {_p_map}, DBP {_pre_dbp}) | HR {_pre_hr} | SI {_p_si} | DSI {_p_dsi}"

        _post_auto_str = ""
        if _post_sbp > 0 and _post_dbp > 0:
            _po_map = round(_post_dbp + (_post_sbp - _post_dbp) / 3.0, 1)
            _po_si = round(_post_hr / _post_sbp, 2) if _post_hr > 0 else 0.0
            _po_dsi = round(_post_hr / _post_dbp, 2) if _post_hr > 0 else 0.0
            _post_auto_str = f"BP {_post_sbp}/{_post_dbp} (MAP {_po_map}, DBP {_post_dbp}) | HR {_post_hr} | SI {_po_si} | DSI {_po_dsi}"

        c_vs1, c_vs2 = st.columns(2)
        with c_vs1:
            txt_high_ino_pre_vs = st.text_input("Pre-Inotrope Vitals (VS / SI / DSI / MAP / DBP)", value=st.session_state.get("txt_high_ino_pre_vs", _pre_auto_str), key="txt_high_ino_pre_vs", placeholder="Auto-filled from Section 8 when entered")
        with c_vs2:
            txt_high_ino_post_vs = st.text_input("Post-Inotrope Vitals (VS / SI / DSI / MAP / DBP)", value=st.session_state.get("txt_high_ino_post_vs", _post_auto_str), key="txt_high_ino_post_vs", placeholder="Auto-filled from Section 8 when entered")

        st.markdown("---")

        # 4. SECTION 13: DAILY WARD ROUND PROGRESSION & MANAGEMENT PLAN
        st.subheader("📅 Section 13: Daily Ward Round Progression & Management Plan")
        st.caption("⚡ Record daily ward round notes with individual dates. All notes are automatically saved and compiled in Tab 8 (Review & Export)!")

        txt_wr_first_sec13 = st.text_area(
            "Ward First Review Note (Edit / Customise)",
            value=st.session_state.get("txt_wr_first_sec13", st.session_state.get("txt_wr_first", "")),
            key="txt_wr_first_sec13",
            height=250
        )

        st.markdown("---")
        st.subheader("🔄 Dynamic Follow-up Ward Reviews")
        fu_count = st.session_state.get("followup_review_count", 1)
        saved_dates = st.session_state.setdefault("saved_followup_dates", {})

        for i_fu in range(1, fu_count + 1):
            st.markdown(f"#### 📅 Progress Review #{i_fu}")
            c_fu_date, _ = st.columns([2, 3])
            with c_fu_date:
                widget_key = f"_t6e_fu_date_widget_{i_fu}"
                saved_date = _get_saved_followup_date(i_fu)

                if widget_key not in st.session_state or st.session_state[widget_key] is None:
                    st.session_state[widget_key] = saved_date

                dt_wr_followup = st.date_input(
                    f"Follow-Up Review #{i_fu} Date",
                    value=st.session_state.get(widget_key),
                    format="DD/MM/YYYY",
                    key=widget_key,
                    on_change=_save_followup_date,
                    args=(i_fu, "6e")
                )

                if dt_wr_followup is not None:
                    saved_dates[i_fu] = dt_wr_followup

                effective_date = _get_saved_followup_date(i_fu) or dt_wr_followup
                effective_date = _parse_first_review_date(effective_date)
                st.session_state[f"dt_wr_followup_{i_fu}"] = effective_date

            st.text_area(
                f"Progress Note #{i_fu}",
                value=st.session_state.get(f"txt_wr_fu_{i_fu}", ""),
                key=f"txt_wr_fu_{i_fu}",
                height=220,
                placeholder=f"Record ward progress notes for Review #{i_fu}..."
            )

        if st.button("➕ Add Follow-Up Review Date", key="btn_add_fu_review"):
            st.session_state["followup_review_count"] = fu_count + 1
            st.rerun()

    with tab7:

            st.header("7. Discharge Medication Regimen & Prescriptions")
            st.subheader("Select Prescribed Discharge Medications")
            st.caption("Check ONLY newly initiated or actively prescribed discharge medications below.")

            col_m1, col_m2 = st.columns(2)
            with col_m1:
                m_plavix = st.checkbox("Plavix (Clopidogrel)", value=False, key="chk_m_plavix")
                val_plavix = "75 mg OD (Fixed)" if m_plavix else ""
                m_brilinta = st.checkbox("Brilinta (Ticagrelor)", value=False, key="chk_m_brilinta")
                val_brilinta = ""
                if m_brilinta:
                    bril_d = st.selectbox("Brilinta Dose", ["90 mg BD", "60 mg BD"], key="sel_bril_d")
                    val_brilinta = f"{bril_d}"

                m_panto = st.checkbox("Pantoprazole", value=False, key="chk_m_panto")
                val_panto = "40mg OD (Fixed)" if m_panto else ""

                m_caco3 = st.checkbox("Calcium Carbonate (CaCO3)", value=False, key="chk_m_caco3")
                val_caco3 = ""
                if m_caco3:
                    c1, c2 = st.columns(2)
                    with c1: caco_dose = st.selectbox("Dose", ["500 mg", "1 g", "1.5 g", "2 g"], key="sel_caco_dose")
                    with c2: caco_freq = st.selectbox("Freq", ["BD", "OD", "TDS", "PRN"], key="sel_caco_freq")
                    val_caco3 = f"{caco_dose} {caco_freq}"

                m_rocal = st.checkbox("Rocaltriol / Calcitriol", value=False, key="chk_m_rocal")
                val_rocal = ""
                if m_rocal:
                    c1, c2 = st.columns(2)
                    with c1: rocal_dose = st.selectbox("Dose", ["0.25 mcg", "0.5 mcg", "0.75 mcg", "1 mcg"], key="sel_rocal_dose")
                    with c2: rocal_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_rocal_freq")
                    val_rocal = f"{rocal_dose} {rocal_freq}"

                m_sglt2 = st.checkbox("Dapagliflozin / Empagliflozin", value=False, key="chk_m_sglt2")
                val_sglt2 = ""
                if m_sglt2:
                    sglt2_choice = st.selectbox("Regimen", ["Dapagliflozin 10mg OD (Fixed)", "Empagliflozin 10mg OD", "Empagliflozin 25mg OD"], key="sel_sglt2_choice")
                    val_sglt2 = sglt2_choice

                m_spiro = st.checkbox("Spironolactone", value=False, key="chk_m_spiro")
                val_spiro = ""
                if m_spiro:
                    c1, c2 = st.columns(2)
                    with c1: spiro_dose = st.selectbox("Dose", ["25 mg", "12.5 mg", "37.5 mg", "50 mg"], key="sel_spiro_dose")
                    with c2: spiro_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_spiro_freq")
                    val_spiro = f"{spiro_dose} {spiro_freq}"

                m_fruse = st.checkbox("Frusemide", value=False, key="chk_m_fruse")
                val_fruse = ""
                if m_fruse:
                    c1, c2 = st.columns(2)
                    with c1: fruse_dose = st.selectbox("Dose", ["40 mg", "20 mg", "60 mg", "80 mg"], key="sel_fruse_dose")
                    with c2: fruse_freq = st.selectbox("Freq", ["OD", "BD", "TDS", "QID", "PRN"], key="sel_fruse_freq")
                    val_fruse = f"{fruse_dose} {fruse_freq}"

                m_amlo = st.checkbox("Amlodipine", value=False, key="chk_m_amlo")
                val_amlo = ""
                if m_amlo:
                    c1, c2 = st.columns(2)
                    with c1: amlo_dose = st.selectbox("Dose", ["5 mg", "2.5 mg", "7.5 mg", "10 mg"], key="sel_amlo_dose")
                    with c2: amlo_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_amlo_freq")
                    val_amlo = f"{amlo_dose} {amlo_freq}"

                m_felodipine = st.checkbox("Felodipine", value=False, key="chk_m_felodipine")
                val_felodipine = ""
                if m_felodipine:
                    c1, c2 = st.columns(2)
                    with c1: felod_dose = st.selectbox("Dose", ["5 mg", "2.5 mg", "10 mg"], key="sel_felod_dose")
                    with c2: felod_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_felod_freq")
                    val_felodipine = f"{felod_dose} {felod_freq}"

                m_glyprin = st.checkbox("Glyprin / Aspirin", value=False, key="chk_m_glyprin")
                val_glyprin = "100mg OD (Fixed)" if m_glyprin else ""

                m_atorva = st.checkbox("Atorvastatin", value=False, key="chk_m_atorva")
                val_atorva = ""
                if m_atorva:
                    c1, c2 = st.columns(2)
                    with c1: atorva_dose = st.selectbox("Dose", ["40 mg", "20 mg", "10 mg", "80 mg"], key="sel_atorva_dose")
                    with c2: atorva_freq = st.selectbox("Freq", ["ON", "OD", "BD", "PRN"], key="sel_atorva_freq")
                    val_atorva = f"{atorva_dose} {atorva_freq}"

            with col_m2:
                m_biso = st.checkbox("Bisoprolol", value=False, key="chk_m_biso")
                val_biso = ""
                if m_biso:
                    c1, c2 = st.columns(2)
                    with c1: biso_dose = st.selectbox("Dose", ["2.5 mg", "1.25 mg", "3.75 mg", "5 mg", "7.5 mg", "10 mg"], key="sel_biso_dose")
                    with c2: biso_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_biso_freq")
                    val_biso = f"{biso_dose} {biso_freq}"

                m_metop = st.checkbox("Metoprolol", value=False, key="chk_m_metop")
                val_metop = ""
                if m_metop:
                    c1, c2 = st.columns(2)
                    with c1: metop_dose = st.selectbox("Dose", ["50 mg", "25 mg", "100 mg"], key="sel_metop_dose")
                    with c2: metop_freq = st.selectbox("Freq", ["BD", "OD", "PRN"], key="sel_metop_freq")
                    val_metop = f"{metop_dose} {metop_freq}"

                m_carved = st.checkbox("Carvedilol", value=False, key="chk_m_carved")
                val_carved = ""
                if m_carved:
                    c1, c2 = st.columns(2)
                    with c1: carved_dose = st.selectbox("Dose", ["6.25 mg", "3.125 mg", "12.5 mg", "25 mg"], key="sel_carved_dose")
                    with c2: carved_freq = st.selectbox("Freq", ["BD", "OD", "PRN"], key="sel_carved_freq")
                    val_carved = f"{carved_dose} {carved_freq}"

                m_perin = st.checkbox("Perindopril", value=False, key="chk_m_perin")
                val_perin = ""
                if m_perin:
                    c1, c2 = st.columns(2)
                    with c1: perin_dose = st.selectbox("Dose", ["4 mg", "2 mg", "8 mg"], key="sel_perin_dose")
                    with c2: perin_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_perin_freq")
                    val_perin = f"{perin_dose} {perin_freq}"

                m_arni = st.checkbox("Entresto (Sacubitril/Valsartan)", value=False, key="chk_m_arni")
                val_arni = ""
                if m_arni:
                    c1, c2 = st.columns(2)
                    with c1: arni_dose = st.selectbox("Dose", ["50 mg", "100 mg", "200 mg"], key="sel_arni_dose")
                    with c2: arni_freq = st.selectbox("Freq", ["BD", "OD", "PRN"], key="sel_arni_freq")
                    val_arni = f"{arni_dose} {arni_freq}"

                m_metformin = st.checkbox("Metformin", value=False, key="chk_m_metformin")
                val_metformin = ""
                if m_metformin:
                    c1, c2, c3 = st.columns(3)
                    with c1: met_form = st.selectbox("Form", ["IR", "XR"], key="sel_met_form")
                    with c2: met_dose = st.selectbox("Dose", ["500 mg", "850 mg", "1000 mg", "1 g"], key="sel_met_dose")
                    with c3: met_freq = st.selectbox("Freq", ["BD", "OD", "TDS", "PRN"], key="sel_met_freq")
                    val_metformin = f"Metformin {met_form} {met_dose} {met_freq}"

                m_gliclazide = st.checkbox("Gliclazide", value=False, key="chk_m_gliclazide")
                val_gliclazide = ""
                if m_gliclazide:
                    c1, c2, c3 = st.columns(3)
                    with c1: glic_form = st.selectbox("Form", ["MR", "Standard"], key="sel_glic_form")
                    with c2: glic_dose = st.selectbox("Dose", ["60 mg", "30 mg", "90 mg", "120 mg", "80 mg"], key="sel_glic_dose")
                    with c3: glic_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_glic_freq")
                    val_gliclazide = f"Gliclazide {glic_form} {glic_dose} {glic_freq}"

                m_prazosin = st.checkbox("Prazosin", value=False, key="chk_m_prazosin")
                val_prazosin = ""
                if m_prazosin:
                    c1, c2 = st.columns(2)
                    with c1: prazo_dose = st.selectbox("Dose", ["0.5 mg", "1 mg", "1.5 mg", "2 mg"], key="sel_prazo_dose")
                    with c2: prazo_freq = st.selectbox("Freq", ["TDS", "QID", "BD", "PRN"], key="sel_prazo_freq")
                    val_prazosin = f"{prazo_dose} {prazo_freq}"

                m_zincofer = st.checkbox("Zincofer", value=False, key="chk_m_zincofer")
                val_zincofer = ""
                if m_zincofer:
                    c1, c2 = st.columns(2)
                    with c1: zinc_dose = st.selectbox("Dose", ["1 tablet", "2 tablets"], key="sel_zinc_dose")
                    with c2: zinc_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_zinc_freq")
                    val_zincofer = f"{zinc_dose} {zinc_freq}"

                m_vit = st.checkbox("Vit B12 / Folate / Multivitamins", value=False, key="chk_m_vit")
                val_vit = ""
                if m_vit:
                    c1, c2 = st.columns(2)
                    with c1: vit_dose = st.selectbox("Dose", ["1 tablet", "2 tablets"], key="sel_vit_dose")
                    with c2: vit_freq = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_vit_freq")
                    val_vit = f"{vit_dose} {vit_freq}"

                m_morphine = st.checkbox("Syp Morphine", value=False, key="chk_m_morphine")
                val_morphine = ""
                if m_morphine:
                    c1, c2 = st.columns(2)
                    with c1: morph_dose = st.text_input("Dosage", value="", key="txt_morph_dose", placeholder="e.g. 5mg / 2.5ml")
                    with c2: morph_freq = st.selectbox("Freq", ["4-hourly", "PRN", "OD", "BD", "TDS", "QID"], key="sel_morph_freq")
                    val_morphine = f"{morph_dose} {morph_freq}"

                m_pcm = st.checkbox("Paracetamol (PCM)", value=False, key="chk_m_pcm")
                val_pcm = ""
                if m_pcm:
                    c1, c2 = st.columns(2)
                    with c1: pcm_dose = st.selectbox("Dose", ["1 g (2 tablets)", "500 mg (1 tablet)"], key="sel_pcm_dose")
                    with c2: pcm_freq = st.selectbox("Freq", ["QID PRN", "TDS PRN", "QID", "TDS", "PRN"], key="sel_pcm_freq")
                    val_pcm = f"{pcm_dose} {pcm_freq}"

                m_salb_mdi = st.checkbox("MDI Salbutamol 100mcg", value=False, key="chk_m_salb_mdi")
                val_salb_mdi = ""
                if m_salb_mdi:
                    c1, c2 = st.columns(2)
                    with c1: salb_d = st.selectbox("Dose", ["2 puffs", "1 puff"], key="sel_salb_mdi_dose")
                    with c2: salb_f = st.selectbox("Freq", ["PRN", "QID", "TDS", "BD"], key="sel_salb_mdi_freq")
                    val_salb_mdi = f"{salb_d} {salb_f}"

                m_berodual = st.checkbox("MDI Berodual (Fenoterol / Ipratropium)", value=False, key="chk_m_berodual")
                val_berodual = ""
                if m_berodual:
                    c1, c2 = st.columns(2)
                    with c1: bero_d = st.selectbox("Dose", ["2 puffs", "1 puff"], key="sel_berodual_dose")
                    with c2: bero_f = st.selectbox("Freq", ["PRN", "QID", "TDS", "BD"], key="sel_berodual_freq")
                    val_berodual = f"{bero_d} {bero_f}"

                m_spiriva = st.checkbox("Respimat Spiriva 2.5mcg", value=False, key="chk_m_spiriva")
                val_spiriva = ""
                if m_spiriva:
                    c1, c2 = st.columns(2)
                    with c1: spir_d = st.selectbox("Dose", ["2 puffs", "1 puff"], key="sel_spiriva_dose")
                    with c2: spir_f = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_spiriva_freq")
                    val_spiriva = f"{spir_d} {spir_f}"

                m_spiolto = st.checkbox("Spiolto Respimat", value=False, key="chk_m_spiolto")
                val_spiolto = ""
                if m_spiolto:
                    c1, c2 = st.columns(2)
                    with c1: spiol_d = st.selectbox("Dose", ["2 puffs", "1 puff"], key="sel_spiolto_dose")
                    with c2: spiol_f = st.selectbox("Freq", ["OD", "BD", "PRN"], key="sel_spiolto_freq")
                    val_spiolto = f"{spiol_d} {spiol_f}"

                m_custom = st.checkbox("Additional / Other Prescribed Discharge Meds", value=False, key="chk_m_custom")
                med_custom = ""
                if m_custom:
                    med_custom = st.text_input("Specify Med Name, Dose & Frequency", value="", key="txt_meds_custom", placeholder="e.g. Syp Lactulose 15ml TDS, Tab Allopurinol 100mg OD")

            st.markdown("---")
            st.subheader("💊 Oral Steroid Tapering Regimen (Prednisolone, Dexamethasone & Custom)")

            # 1. Prednisolone Step-by-Step Tapering
            chk_p_reg = st.checkbox("Prescribe Oral Prednisolone Tapering Regimen", value=st.session_state.get("chk_p_reg", False), key="chk_p_reg")
            pred_steps_list = []
            pred_regimen_summary = ""
            if chk_p_reg:
                p_ind = st.text_input("Indication for Prednisolone", value=st.session_state.get("txt_p_ind", ""), key="txt_p_ind", placeholder="e.g. Severe Pneumonia / ARDS / Asthma Exacerbation")
                st.markdown("**Configure Step-by-Step Prednisolone Tapering Steps (Select Freq: OD, BD, OFF):**")
                pred_doses = ["5 mg", "10 mg", "15 mg", "20 mg", "25 mg", "30 mg", "35 mg", "40 mg", "45 mg", "50 mg", "60 mg", "70 mg", "80 mg"]
                pred_freqs = ["OD", "BD", "OFF"]
                pred_durs = ["3 days", "5 days", "7 days", "10 days", "14 days", "21 days", "1 month"]

                def _render_p_step(step_n, default_d_idx, default_f_idx):
                    f = st.selectbox(f"Step {step_n} Freq", pred_freqs, index=default_f_idx, key=f"sel_p_f{step_n}")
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
                    st.text_area("Oral Prednisolone Regimen Summary Box", value=pred_regimen_summary, height=130, key="txt_pred_summary_box")

            st.markdown("---")

            # 2. Dexamethasone Step-by-Step Regimen
            chk_d_reg = st.checkbox("Prescribe Oral Dexamethasone Regimen", value=st.session_state.get("chk_d_reg", False), key="chk_d_reg")
            dexa_steps_list = []
            dexa_regimen_summary = ""
            if chk_d_reg:
                d_ind = st.text_input("Indication for Dexamethasone", value=st.session_state.get("txt_d_ind", ""), key="txt_d_ind", placeholder="e.g. Covid-19 Pneumonia / Brain Edema")
                st.markdown("**Configure Step-by-Step Dexamethasone Steps (Select Freq: OD, BD, OFF):**")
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
                    st.text_area("Oral Dexamethasone Regimen Summary Box", value=dexa_regimen_summary, height=120, key="txt_dexa_summary_box")

            # 3. Custom Steroid Regimen
            chk_ste_custom = st.checkbox("Other / Custom Steroid Regimen", value=st.session_state.get("chk_ste_custom", False), key="chk_ste_custom")
            if chk_ste_custom:
                txt_ste_custom = st.text_area("Specify Custom Steroid Name, Dose & Schedule", value=st.session_state.get("txt_ste_custom", ""), key="txt_ste_custom", placeholder="e.g. Tab Hydrocortisone 10mg OM + 5mg ON for adrenal insufficiency")



            # ==========================================
            # PREDISCHARGE MEDICATION CONFIRMATION
            # ==========================================
            st.markdown("---")
            st.subheader("💊 Predischarge Medication Confirmation")
            st.caption(
                "Review pre-admission home medications (continued in ward & KIV restart on discharge) "
                "together with newly initiated discharge oral medications, then confirm the final discharge regimen."
            )

            rec_dis = st.session_state.get("home_med_reconciliation") or {}
            ward_home_meds = rec_dis.get("continued_home_meds", [])
            kiv_home_meds = rec_dis.get("kiv_discharge_meds", [])

            confirmed_discharge_meds = []
            pending_discharge_meds = []

            # A. CURRENT WARD HOME MEDICATIONS
            st.markdown("#### A. Currently Continued Ward Medications (from Home Meds)")
            if ward_home_meds:
                for i, (med_name, med_status, med_reason) in enumerate(ward_home_meds):
                    import hashlib
                    medkey = hashlib.sha256(str(med_name).encode("utf-8")).hexdigest()[:12]

                    st.markdown(f"**{med_name}**")
                    decision = st.selectbox(
                        "Discharge Decision",
                        [
                            "Pending decision",
                            "Continue at current ward dose",
                            "Continue at different discharge dose",
                            "Withhold on discharge",
                            "Discontinue on discharge"
                        ],
                        key=f"predis_ward_decision_{medkey}"
                    )

                    discharge_regimen = ""
                    if decision == "Continue at current ward dose":
                        st.caption(f"Current ward regimen: {med_name}")
                        discharge_regimen = st.text_input(
                            "Confirm Full Discharge Medication & Regimen",
                            value=str(med_name).strip(),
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
                                "reason": med_reason
                            })
                            st.success(f"Confirmed: {discharge_regimen}")
                        else:
                            pending_discharge_meds.append(med_name)
                            if approved and not discharge_regimen:
                                st.error("Enter the full discharge regimen.")
                    elif decision == "Pending decision":
                        pending_discharge_meds.append(med_name)

                    st.markdown("---")
            else:
                st.info("No home medications marked as 'Currently continued in ward' in Tab 5 yet.")

            # B. KIV RESTART HOME MEDICATIONS
            st.markdown("#### B. Withheld in Ward — KIV Restart on Discharge")
            if kiv_home_meds:
                for i, kiv_item in enumerate(kiv_home_meds):
                    original, proposed, old_approved, reason = kiv_item
                    import hashlib
                    medkey = hashlib.sha256(str(original).encode("utf-8")).hexdigest()[:12]

                    st.markdown(f"**Original: {original}**")
                    st.caption(f"Previously proposed: {proposed or 'Not recorded'}")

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
                            st.success(f"Confirmed restart: {original} → {final_regimen}")
                        else:
                            pending_discharge_meds.append(original)
                            if restart_approved and not final_regimen:
                                st.error("Enter the discharge dose and frequency before confirming restart.")
                    elif restart_decision == "Pending decision":
                        pending_discharge_meds.append(original)

                    st.markdown("---")
            else:
                st.info("No withheld home medications marked as 'KIV restart on discharge' in Tab 5 yet.")

            # C. NEWLY INITIATED DISCHARGE MEDICATIONS
            st.markdown("#### C. Newly Initiated Discharge Medications")
            new_discharge_meds = _get_new_discharge_meds(st.session_state)
            if new_discharge_meds:
                for med_name, proposed_dose in new_discharge_meds:
                    med_key = re.sub(r"[^a-zA-Z0-9_]", "_", med_name.lower())
                    st.markdown(f"**{med_name}**")
                    st.caption(f"Proposed discharge regimen: {proposed_dose}")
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
                        st.success(f"Confirmed: {final_regimen}")
                    else:
                        pending_discharge_meds.append(med_name)
                        if approved and not final_regimen:
                            st.error("Enter the full discharge regimen.")
                    st.markdown("---")
            else:
                st.info("No newly initiated discharge medications selected.")

            # SAVE CONFIRMED DISCHARGE DATA
            st.session_state["confirmed_discharge_meds"] = confirmed_discharge_meds.copy()
            st.session_state["pending_discharge_meds"] = pending_discharge_meds.copy()

            st.markdown("#### Confirmed Discharge Medication Preview")
            if confirmed_discharge_meds:
                for med in confirmed_discharge_meds:
                    if med.get("decision") == "Restart on discharge":
                        st.markdown(f"• **{med['original']}** → Restart at **{med['regimen']}**")
                    else:
                        st.markdown(f"• **{med['regimen']}** [{med['decision']}]")
            else:
                st.info("No discharge medications confirmed yet.")

            if pending_discharge_meds:
                st.warning("Some medications require a discharge decision or completed prescription details.")

            st.markdown("---")
            st.subheader("📋 Live Medication Reconciliation Summary Box")
            st.caption("⚡ Complete live reconciliation of home medications, continued ward meds, new discharge prescriptions, steroid tapering regimens, and withheld medications:")

            rec_data = _get_reconciled_meds_data(st.session_state)
            confirmed_med_preview = _get_confirmed_discharge_meds_summary(st.session_state)
            live_home_meds_list = rec_data['home_meds_list']
            live_continued_home_meds = rec_data['continued_home_meds']
            live_withheld_home_meds = rec_data['withheld_home_meds']
            live_pred_regimen_summary = rec_data['pred_regimen_summary']
            live_dexa_regimen_summary = rec_data['dexa_regimen_summary']
            live_ste_custom_summary = rec_data.get('ste_custom_summary', '')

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

            live_med_preview += "\n3. Group B: Newly Initiated Discharge Medications:\n"
            new_meds_live = _get_new_discharge_meds(st.session_state)
            if new_meds_live:
                for med_idx_live, (med_name, proposed_dose) in enumerate(new_meds_live, start=1):
                    live_med_preview += f"{med_idx_live}. {med_name}: {proposed_dose}\n"
            else:
                live_med_preview += "• Nil newly initiated discharge medications.\n"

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

            live_med_preview = confirmed_med_preview + "\n\n" + live_med_preview
            st.session_state["txt_live_med_preview"] = live_med_preview
            st.text_area("📋 Live Medication Reconciliation Summary Box (Copyable Preview)", value=live_med_preview, height=280, key="txt_live_med_preview")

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

    st.markdown("---")
    st.markdown("### 📅 Confirmed Discharge Date & Outpatient Follow-Up Settings")
    col_exp_dt1, col_exp_dt2 = st.columns(2)
    with col_exp_dt1:
        st.date_input("Confirmed Discharge Date / Date of Referral:", value=st.session_state.get("dis_date"), format="DD/MM/YYYY", key="dis_date_export_tab")
    with col_exp_dt2:
        st.text_input("Discharge Follow-Up Clinic & Plan:", value=st.session_state.get("txt_plan_dis_fup", "AIM Rapid Review Clinic follow-up in 2 weeks"), key="txt_plan_dis_fup_export_tab")
# ==========================================
    # SELECT DATED FOLLOW-UP WARD REVIEW
    # ==========================================

    if "3. Follow-Up" in sel_summary_format:
        fu_count = st.session_state.get("followup_review_count", 1)
        fu_options = list(range(1, fu_count + 1))

        def _resolve_export_fu_date(i):
            saved_dates = st.session_state.get("saved_followup_dates", {}) or {}
            return (
                _parse_first_review_date(st.session_state.get(f"_t6a_fu_date_widget_{i}"))
                or _parse_first_review_date(st.session_state.get(f"_t6e_fu_date_widget_{i}"))
                or _parse_first_review_date(saved_dates.get(i) or saved_dates.get(str(i)))
                or _parse_first_review_date(st.session_state.get(f"dt_wr_followup_{i}"))
            )

        def _get_fu_label(i):
            d_val = _resolve_export_fu_date(i)
            d_str = d_val.strftime("%d/%m/%Y") if d_val else "Date not recorded"
            return f"Progress Review #{i} ({d_str})"

        if st.session_state.get("sel_export_followup_index") not in fu_options:
            st.session_state["sel_export_followup_index"] = 1

        selected_fu = st.selectbox(
            "Select Follow-Up Ward Review to Export",
            fu_options,
            format_func=_get_fu_label,
            key="sel_export_followup_index"
        )

        selected_fu_date = _resolve_export_fu_date(selected_fu)
        selected_fu_notes = (
            st.session_state.get(f"txt_wr_fu_{selected_fu}", "")
            or st.session_state.get(f"txt_wr_followup_{selected_fu - 1}", "")
        ).strip()

        st.session_state["selected_followup_date"] = selected_fu_date
        st.session_state["selected_followup_notes"] = selected_fu_notes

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
            "Main Presentation: " + (presentation if presentation else "Readmission after discharge day after\nSob\nUnwell\nHypotension") + "\n\n\n"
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
            "• TCA AIM Rapid Review Clinic Plan: " + (aim_clinic_plan or "Review symp\nCxr") + "\n"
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

            if is_fu:
                selected_fu_notes_w = st.session_state.get("selected_followup_notes", "").strip()
                if selected_fu_notes_w:
                    add_sec_heading("• 8. SELECTED FOLLOW-UP WARD PROGRESS")
                    p_fu = doc.add_paragraph()
                    p_fu.add_run(selected_fu_notes_w)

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

            meds_summary_str = _get_active_inpatient_meds_summary(st.session_state) or "No active inpatient medications recorded"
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
                selected_fu_notes_p = st.session_state.get("selected_followup_notes", "").strip()
                if selected_fu_notes_p:
                    from xml.sax.saxutils import escape
                    story.append(
                        Paragraph(
                            "• 8. SELECTED FOLLOW-UP WARD PROGRESS",
                            h_style
                        )
                    )
                    fu_pdf_text = "<br/>".join(
                        escape(line)
                        for line in selected_fu_notes_p.splitlines()
                    )
                    story.append(Paragraph(fu_pdf_text, body_style))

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
