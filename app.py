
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

        if _is_system_or_widget_key(k) or k in ("ed_serial_pocus", "ed_hd_order_chart") or str(k).startswith(("ed_serial_pocus_", "ed_hd_order_chart_")):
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

    if isinstance(st.session_state.get("serial_pocus_rows"), list) and st.session_state["serial_pocus_rows"]:
        st.session_state["_serial_pocus_seed"] = st.session_state["serial_pocus_rows"]
    if isinstance(st.session_state.get("hd_order_chart_rows"), list) and st.session_state["hd_order_chart_rows"]:
        st.session_state["_hd_order_chart_seed"] = st.session_state["hd_order_chart_rows"]
    for ed_k in [
        "ed_serial_pocus",
        "ed_hd_order_chart",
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
        if _is_system_or_widget_key(k) or k in ("ed_serial_pocus", "ed_hd_order_chart") or str(k).startswith(("ed_serial_pocus_", "ed_hd_order_chart_")):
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
    if isinstance(st.session_state.get("serial_pocus_rows"), list) and st.session_state["serial_pocus_rows"]:
        st.session_state["_serial_pocus_seed"] = st.session_state["serial_pocus_rows"]
    if isinstance(st.session_state.get("hd_order_chart_rows"), list) and st.session_state["hd_order_chart_rows"]:
        st.session_state["_hd_order_chart_seed"] = st.session_state["hd_order_chart_rows"]
    for ed_k in ["ed_serial_pocus", "ed_hd_order_chart", "mob_editor_labs", "mob_editor_abg", "df_labs_template", "df_abg_template"]:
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

    if not ss.get("chk_ivc_gt2", False):
        pass
    if ss.get("sel_pocus_vessels_status") == "Done":
        ivc = ss.get("num_ivc_diam")
        coll = ss.get("sel_ivc_coll", "Not Examined")
        vexus = ss.get("sel_vexus_grade", "Not Done") if ss.get("chk_ivc_gt2", False) else "Not Done"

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

    if ss.get("chk_pocus_usg_kub"):
        _kub = str(ss.get("txt_pocus_usg_kub", "") or "").strip()
        findings.append(f"USG KUB: {_kub or 'Performed; findings not recorded'}")
    if ss.get("chk_pocus_usg_abd"):
        _abd = str(ss.get("txt_pocus_usg_abd", "") or "").strip()
        findings.append(f"USG Abdomen: {_abd or 'Performed; findings not recorded'}")
    if ss.get("chk_pocus_usg_soft"):
        _sft = str(ss.get("txt_pocus_usg_soft", "") or "").strip()
        findings.append(f"USG MSK/Thyroid/Breast/LN: {_sft or 'Performed; findings not recorded'}")
    _oi = str(ss.get("txt_overall_interpretation", "") or "").strip()
    if _oi:
        findings.append(f"Overall Interpretation: {_oi}")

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
    l_rox = round((live_spo2 / (fio2_calc / 100.0)) / live_rr, 2) if (live_spo2 > 0 and live_rr > 0 and fio2_calc > 0) else 0.0
    l_rox_hr = round((l_rox / live_hr) * 100.0, 2) if (l_rox > 0 and live_hr > 0) else 0.0
    _l_rox_base = float(st.session_state.get("num_rox_baseline", 0.0) or 0.0)
    l_delta_rox = round(l_rox - _l_rox_base, 2) if (l_rox > 0 and _l_rox_base > 0) else 0.0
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
        _d_rox_s = f", ΔROX {l_delta_rox:+.2f}" if _l_rox_base > 0 else ""
        spo2_val_str += f", P/F {l_pf}, ROX {l_rox}, ROX-HR {l_rox_hr}{_d_rox_s})"
    else:
        spo2_val_str += ")"
    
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


    def _is_neg_plan(_val):
        _s = str(_val or "").strip().lower()
        return (not _s) or _s in ("none", "nil", "none / not required", "off / none", "not applicable", "nil / not applicable", "n/a", "no")

    _p_items = []
    if not _is_neg_plan(plan_resp):
        _p_items.append(f"Respiratory & Oxygenation: {plan_resp}")
    if not _is_neg_plan(plan_cvs):
        _p_items.append(f"Circulatory & Inotropes: {plan_cvs}")
    _fl_line = (f"{plan_fluid} {drainage_summary}").strip()
    if not _is_neg_plan(_fl_line):
        _fl_full = f"Fluid Strategy & Balance: {_fl_line}"
        if not _is_neg_plan(meds_summary_str):
            _fl_full += f" | IV & Oral Meds: {meds_summary_str}"
        _p_items.append(_fl_full)
    elif not _is_neg_plan(meds_summary_str):
        _p_items.append(f"IV & Oral Meds: {meds_summary_str}")
    if not _is_neg_plan(plan_dm):
        _dm_line = f"Glycemic Management: {plan_dm}"
        if not _is_neg_plan(dxt_summary):
            _dm_line += f" | DXT Top-Up: {dxt_summary}"
        _p_items.append(_dm_line)
    if not _is_neg_plan(plan_family):
        _p_items.append(f"Family Communication & Direction of Care: {plan_family}")
    if not _is_neg_plan(plan_abx):
        _p_items.append(f"Antibiotics: {plan_abx}")
    if not _is_neg_plan(plan_standard):
        _p_items.append(f"Supportive Care: {plan_standard}")
    _spec_plan_txt = str(ss.get("txt_ward_spec_plan", "") or "").strip()
    if _spec_plan_txt:
        _p_items.append(f"Specific Plan:\n{_spec_plan_txt}")
    plan_acute_block = "A. Acute Management Plan"
    for _pi_idx, _pi_txt in enumerate(_p_items, start=1):
        plan_acute_block += f"\n{_pi_idx}) {_pi_txt}"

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
    calc_rox_index = round((num_spo2_pct / (num_fio2_pct / 100.0)) / num_rr_min, 2) if (num_spo2_pct > 0 and num_fio2_pct > 0 and num_rr_min > 0) else 0.0
    _hr_for_rox = float(ss.get("num_hr_bpm", 0) or 0)
    calc_rox_hr_index = round((calc_rox_index / _hr_for_rox) * 100.0, 2) if (calc_rox_index > 0 and _hr_for_rox > 0) else 0.0
    _base_rox_ss = float(ss.get("num_rox_baseline", 0.0) or 0.0)
    calc_delta_rox = round(calc_rox_index - _base_rox_ss, 2) if (calc_rox_index > 0 and _base_rox_ss > 0) else 0.0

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
        ("Procalcitonin / D-Dimer", "ng/mL"), ("CK", "U/L"), ("LDH", "U/L")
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
        nebs.append(f"Neb GTN 5mg ({ss.get('sel_plan_gtn_freq', 'PRN')})")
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

    if ss.get('chk_p_acute_dm'):
        _dm_types = ", ".join(ss.get('mult_p_acute_dm_type', []) or [])
        _dm_ppt = str(ss.get('txt_p_dka_ppt', '') or '').strip()
        _dm_rmk = str(ss.get('txt_p_acute_dm_remarks', '') or '').strip()
        _dm_str = f"Acute DM Complication ({_dm_types})" if _dm_types else "Acute DM Complication"
        if _dm_ppt: _dm_str += f" — Ppt: {_dm_ppt}"
        if _dm_rmk: _dm_str += f": {_dm_rmk}"
        pri_list.append(_dm_str)

    if ss.get('chk_p_thyroid_emerg'):
        _th_types = ", ".join(ss.get('mult_p_thyroid_emerg_type', []) or [])
        _th_rmk = str(ss.get('txt_p_thyroid_remarks', '') or '').strip()
        _th_str = f"Thyroid Emergency ({_th_types})" if _th_types else "Thyroid Emergency"
        if _th_rmk: _th_str += f": {_th_rmk}"
        pri_list.append(_th_str)

    if ss.get('chk_p_heart_block'):
        _hb_type = ss.get('sel_p_heart_block_type', '')
        _hb_rmk = str(ss.get('txt_p_heart_block_remarks', '') or '').strip()
        _hb_str = f"Heart Block ({_hb_type})" if _hb_type else "Heart Block"
        if _hb_rmk: _hb_str += f": {_hb_rmk}"
        pri_list.append(_hb_str)

    if ss.get('chk_p_tropical'):
        _tr_types = ", ".join(ss.get('mult_p_tropical_type', []) or [])
        _tr_rmk = str(ss.get('txt_p_tropical_remarks', '') or '').strip()
        _tr_str = f"Tropical Disease ({_tr_types})" if _tr_types else "Tropical Disease"
        if _tr_rmk: _tr_str += f": {_tr_rmk}"
        pri_list.append(_tr_str)

    if ss.get('chk_p_haem_emerg'):
        _hm_types = ", ".join(ss.get('mult_p_haem_emerg_type', []) or [])
        _hm_rmk = str(ss.get('txt_p_haem_remarks', '') or '').strip()
        _hm_str = f"Haematological / Oncological Emergency ({_hm_types})" if _hm_types else "Haematological / Oncological Emergency"
        if _hm_rmk: _hm_str += f": {_hm_rmk}"
        pri_list.append(_hm_str)

    if ss.get('chk_p_agib'):
        _gb_type = ss.get('sel_p_agib_type', '')
        _gb_cause = str(ss.get('txt_p_agib_cause', '') or '').strip()
        _gb_grade = str(ss.get('txt_p_agib_grade', '') or '').strip()
        _gb_str = f"Acute GI Bleed ({_gb_type})" if _gb_type else "Acute GI Bleed"
        if _gb_cause: _gb_str += f" — Cause: {_gb_cause}"
        if _gb_grade: _gb_str += f" [Grade: {_gb_grade}]"
        pri_list.append(_gb_str)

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
    comorb_list = []
    if ss.get('chk_c_hf'):
        hf_st = ss.get('sel_hf_stage', '')
        hf_sub = ss.get('sel_hf_subtype', '')
        hf_d = ss.get('txt_hf_detail_pre', '').strip() or ss.get('txt_hf_detail_symp', '').strip() or ss.get('txt_hf_detail_adv', '').strip() or ss.get('txt_hf_detail_atrisk', '').strip() or ss.get('txt_hf_detail', '').strip()
        hf_str = f"Heart Failure ({hf_st})" if hf_st else "Heart Failure"
        if hf_sub: hf_str += f" [{hf_sub}]"
        if hf_d: hf_str += f": {hf_d}"
        comorb_list.append(hf_str)
    if ss.get('chk_c_ckd_early'):
        ckd_st = ss.get('sel_ckd_stage_early', '')
        ckd_b = ss.get('txt_ckd_baseline', '').strip()
        comorb_list.append(f"CKD ({ckd_st}){f' - Baseline Creat: {ckd_b}' if ckd_b else ''}")
    if ss.get('chk_c_esrf'):
        e_cat = ss.get('sel_esrf_cat', '')
        e_d = ss.get('txt_esrf_detail', '').strip()
        comorb_list.append(f"ESRF ({e_cat}){f': {e_d}' if e_d else ''}")
    if ss.get('chk_c_cad'):
        cad_d = ss.get('txt_cad_detail', '').strip()
        comorb_list.append(f"Coronary Artery Disease (CAD): {cad_d if cad_d else 'Diagnosed'}")
    if ss.get('chk_c_dm'):
        dm_d = ss.get('txt_dm_detail', '').strip()
        comorb_list.append(f"Diabetes Mellitus (DM): {dm_d if dm_d else 'Diagnosed'}")
    if ss.get('chk_c_htn'): comorb_list.append("Hypertension (HTN)")
    if ss.get('chk_c_dyslip'):
        _dys_d = str(ss.get('txt_c_dyslip_detail', '') or '').strip()
        comorb_list.append(f"Dyslipidemia: {_dys_d}" if _dys_d else "Dyslipidemia")
    if ss.get('chk_c_obesity'):
        _ob_cls = ss.get('sel_c_ob_class', 'Obesity')
        _ob_bmi = str(ss.get('txt_c_ob_bmi', '') or '').strip()
        _ob_bw = str(ss.get('txt_c_ob_bw', '') or '').strip()
        _ob_meta = [x for x in [f"BMI {_ob_bmi}" if _ob_bmi else "", f"BW {_ob_bw} kg" if _ob_bw else ""] if x]
        comorb_list.append(f"{_ob_cls} ({', '.join(_ob_meta)})" if _ob_meta else _ob_cls)
    if ss.get('chk_c_oad'):
        _oad_d = str(ss.get('txt_c_oad_detail', '') or '').strip()
        comorb_list.append(f"Obstructive Airway Disease: {_oad_d}" if _oad_d else "Obstructive Airway Disease")
    if ss.get('chk_c_rad'):
        _rad_d = str(ss.get('txt_c_rad_detail', '') or '').strip()
        comorb_list.append(f"Restrictive Airway Disease: {_rad_d}" if _rad_d else "Restrictive Airway Disease")
    if ss.get('chk_c_chd'):
        _chd_d = str(ss.get('txt_c_chd_detail', '') or '').strip()
        comorb_list.append(f"Congenital Heart Disease: {_chd_d}" if _chd_d else "Congenital Heart Disease")

    other_sec = ss.get('txt_other_secondary', '').strip()
    if other_sec:
        sec_list.append(other_sec)
    other_comorb = ss.get('txt_other_comorb', '').strip()
    if other_comorb:
        comorb_list.append(other_comorb)

    # ==========================================
    # STRUCTURED PROBLEM LIST: PRI / SEC / COMORBIDITIES
    # ==========================================
    sections = []
    if pri_list:
        sections.append("Primary Diagnosis:\n" + "\n".join(f"{idx}. {p}" for idx, p in enumerate(pri_list, start=1)))
    if sec_list:
        sections.append("Secondary Diagnosis:\n" + "\n".join(f"{idx}. {p}" for idx, p in enumerate(sec_list, start=1)))
    if comorb_list:
        sections.append("Comorbidities:\n" + "\n".join(f"{idx}. {p}" for idx, p in enumerate(comorb_list, start=1)))

    if not sections:
        return "1. No diagnoses selected"

    return "\n\n".join(sections)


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
        if _is_system_or_widget_key(k) or k in ("ed_serial_pocus", "ed_hd_order_chart") or str(k).startswith(("ed_serial_pocus_", "ed_hd_order_chart_")):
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
    if st.session_state.get("_pending_demo_updates"):
        for _dk, _dv in st.session_state.pop("_pending_demo_updates").items():
            st.session_state[_dk] = _dv

    if st.session_state.get("_demo_scan_msg"):
        _dmk, _dmt = st.session_state.pop("_demo_scan_msg")
        if _dmk == "success":
            st.success(_dmt)
        else:
            st.warning(_dmt)

    with st.expander("⚡ Quick-Fill Demographics (Paste Text or AI Photo Scanner)", expanded=False):
        _dtab_txt, _dtab_ai = st.tabs(["📋 Quick-Paste Text", "🤖 AI Photo Scanner (Gemini Vision)"])
        with _dtab_txt:
            st.caption("Paste patient label / registration text (from WhatsApp, EHR, or iPhone Live Text) to auto-fill Name, RN, IC, Age/Sex, Phone, Caretaker, Ward/Bed & Address.")
            txt_qp_demo = st.text_area(
                "Paste demographics text here",
                key="txt_qp_demo",
                height=110,
                placeholder="e.g.\nName: ...\nRN: 123456\nIC: 600101-07-5555\nPhone: 012-3456789\nWard/Bed: Ward 4 / Bed 12\nAddress: No 1, Jalan ..."
            )
            if st.button("⚡ Parse Demographics", key="btn_parse_qp_demo"):
                _draw = str(st.session_state.get("txt_qp_demo", "") or "")
                _dupd = {}

                def _grab(_pat, _flags=re.IGNORECASE):
                    _m = re.search(_pat, _draw, flags=_flags)
                    return _m.group(1).strip() if _m else ""

                _d_name = _grab(r"(?:Patient\s*Name|Full\s*Name|Name)\s*[:\-]\s*([^\n]+)")
                if _d_name:
                    _dupd["patient_name"] = _d_name
                _d_rn = _grab(r"(?:RN\s*/\s*MRN|RN|MRN|Reg\.?\s*No\.?)\s*[:\-]\s*([^\n]+)")
                if _d_rn:
                    _dupd["rn_mrn"] = _d_rn
                _d_ic = _grab(r"(?:NRIC\s*/\s*Passport(?:\s*No\.?)?|NRIC|I/?C(?:\s*No\.?)?|Passport)\s*[:\-]\s*([^\n]+)")
                if not _d_ic:
                    _m_myic = re.search(r"\b(\d{6}-?\d{2}-?\d{4})\b", _draw)
                    if _m_myic:
                        _d_ic = _m_myic.group(1)
                if _d_ic:
                    _dupd["ic_passport"] = _d_ic
                _d_age = _grab(r"(?:Age\s*/\s*(?:Sex|Gender)|Age)\s*[:\-]\s*([^\n]+)")
                if _d_age:
                    _dupd["age_sex"] = _d_age
                _d_ph = _grab(r"(?:Contact(?:\s*No\.?)?|Phone(?:\s*No\.?)?|Tel(?:\.)?|HP|Mobile)\s*[:\-]\s*([^\n]+)")
                if not _d_ph:
                    _m_myph = re.search(r"\b(01\d[\-\s]?\d{3,4}[\-\s]?\d{4}|0\d[\-\s]?\d{7,8})\b", _draw)
                    if _m_myph:
                        _d_ph = _m_myph.group(1)
                if _d_ph:
                    _dupd["contact_num"] = _d_ph
                _d_ct = _grab(r"(?:Caretaker|Next\s*of\s*Kin|NOK|Waris)\s*[:\-]\s*([^\n]+)")
                if _d_ct:
                    _dupd["caretaker"] = _d_ct
                _d_wb = _grab(r"(?:Ward\s*/\s*Bed(?:\s*No\.?)?|Ward|Bed)\s*[:\-]\s*([^\n]+)")
                if _d_wb:
                    _dupd["ward_bed"] = _d_wb
                _d_addr = _grab(r"(?:Address|Alamat|Addr)\s*[:\-]\s*([\s\S]+?)(?=\n\s*(?:Name|RN|MRN|IC|NRIC|Phone|Tel|HP|Ward|Bed|Adm|Date|Caretaker|NOK)\b|$)")
                if _d_addr:
                    _dupd["address"] = re.sub(r"\s*\n\s*", ", ", _d_addr).strip(" ,")
                _d_adm = _grab(r"(?:Admission\s*Date|Adm(?:\.?\s*Date)?|DOA)\s*[:\-]\s*(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})")
                if _d_adm:
                    _ma = re.match(r"(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})", _d_adm)
                    if _ma:
                        try:
                            _ay = int(_ma.group(3))
                            if _ay < 100:
                                _ay += 2000
                            _dupd["adm_date"] = datetime.date(_ay, int(_ma.group(2)), int(_ma.group(1)))
                        except Exception:
                            pass

                if _dupd:
                    st.session_state["_pending_demo_updates"] = _dupd
                    st.session_state["_demo_scan_msg"] = ("success", "Filled demographics: " + ", ".join(_dupd.keys()))
                    st.rerun()
                else:
                    st.warning("No matching demographics fields found. Try labeling lines like Name:, RN:, IC:, Phone:, Address:")

        with _dtab_ai:
            st.caption("Upload a photo of a hospital patient sticker, registration slip, or admission sheet. Uses `GEMINI_API_KEY` from Streamlit Secrets. *Note: uploading identifiable patient data sends it to an external API—only use per your hospital's privacy/PDPA policy.*")
            _ai_demo_photo = st.file_uploader("Upload demographics photo (JPG / PNG)", type=["png", "jpg", "jpeg"], key="fu_ai_demo_photo")
            if _ai_demo_photo is not None:
                st.image(_ai_demo_photo, caption=_ai_demo_photo.name, use_container_width=True)
            if st.button("✨ Extract Demographics with AI", key="btn_ai_demo_extract", disabled=(_ai_demo_photo is None)):
                _demo_key = ""
                try:
                    _demo_key = str(st.secrets.get("GEMINI_API_KEY", "") or "").strip()
                except Exception:
                    _demo_key = ""
                if not _demo_key:
                    import os as _os_dm
                    _demo_key = str(_os_dm.environ.get("GEMINI_API_KEY", "") or "").strip()
                if not _demo_key:
                    st.error("GEMINI_API_KEY is not set in Streamlit Secrets.")
                else:
                    try:
                        import json as _json_dm
                        from google import genai as _genai_dm
                        from google.genai import types as _genai_dm_t

                        _client_dm = _genai_dm.Client(api_key=_demo_key)
                        _dm_prompt = (
                            "Extract patient demographics from this hospital sticker / registration sheet photo into STRICT JSON only (no markdown, no explanation). "
                            "Use ONLY these keys when visible (strings, omit missing keys): "
                            "patient_name, rn_mrn, ic_passport, age_sex (e.g. '67 / Female'), "
                            "sel_nationality ('Malaysian' or 'Foreigner'), contact_num, caretaker, "
                            "ward_bed, address, adm_date (DD/MM/YYYY)."
                        )
                        with st.spinner("Reading demographics photo with Gemini Vision..."):
                            _resp_dm = _client_dm.models.generate_content(
                                model="gemini-3.5-flash-lite",
                                contents=[
                                    _genai_dm_t.Part.from_bytes(data=_ai_demo_photo.getvalue(), mime_type=_ai_demo_photo.type or "image/jpeg"),
                                    _dm_prompt,
                                ],
                            )
                        _dm_raw = str(_resp_dm.text or "").strip()
                        _dm_raw = re.sub(r"^```(?:json)?\s*", "", _dm_raw, flags=re.IGNORECASE)
                        _dm_raw = re.sub(r"\s*```$", "", _dm_raw).strip()
                        _dm_data = _json_dm.loads(_dm_raw)
                        _dupd = {}
                        for _dk in ("patient_name", "rn_mrn", "ic_passport", "age_sex", "contact_num", "caretaker", "ward_bed", "address"):
                            _dv = str(_dm_data.get(_dk, "") or "").strip()
                            if _dv:
                                _dupd[_dk] = _dv
                        _dnat = str(_dm_data.get("sel_nationality", "") or "").strip()
                        if _dnat in ("Malaysian", "Foreigner"):
                            _dupd["sel_nationality"] = _dnat
                        _dadm = str(_dm_data.get("adm_date", "") or "").strip()
                        _mda = re.match(r"(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})", _dadm)
                        if _mda:
                            try:
                                _dy = int(_mda.group(3))
                                if _dy < 100:
                                    _dy += 2000
                                _dupd["adm_date"] = datetime.date(_dy, int(_mda.group(2)), int(_mda.group(1)))
                            except Exception:
                                pass
                        if _dupd:
                            st.session_state["_pending_demo_updates"] = _dupd
                            st.session_state["_demo_scan_msg"] = ("success", "AI filled demographics: " + ", ".join(_dupd.keys()))
                            st.rerun()
                        else:
                            st.warning("No demographics fields could be read from this photo.")
                    except Exception as _dm_err:
                        st.error(f"Could not extract demographics: {_dm_err}")

    col1, col2 = st.columns(2)
    with col1:
        patient_name = st.text_input("Patient Full Name", value="", key="patient_name")
        rn_mrn = st.text_input("RN / MRN", value="", key="rn_mrn")
        ic_passport = st.text_input("NRIC / Passport No.", value="", key="ic_passport")
        _ic_digits = re.sub(r"\D", "", str(ic_passport or ""))
        if len(_ic_digits) >= 6:
            try:
                _iyy = int(_ic_digits[0:2])
                _imm = int(_ic_digits[2:4])
                _idd = int(_ic_digits[4:6])
                _today_ic = datetime.date.today()
                _icur_yy = _today_ic.year % 100
                _ibirth_yr = (2000 + _iyy) if _iyy <= _icur_yy else (1900 + _iyy)
                _ibdob = datetime.date(_ibirth_yr, _imm, _idd)
                _iage = _today_ic.year - _ibdob.year - ((_today_ic.month, _today_ic.day) < (_ibdob.month, _ibdob.day))
                if 0 <= _iage <= 125:
                    st.session_state["calc_pt_age"] = int(_iage)
                    _igen_str = ""
                    if len(_ic_digits) == 12:
                        _igen_str = "Male" if (int(_ic_digits[-1]) % 2 == 1) else "Female"
                        st.session_state["_ic_auto_gender"] = _igen_str
                    _ic_cap = f"Auto from MY IC: **{_iage} yo**" + (f" / **{_igen_str}**" if _igen_str else "")
                    st.caption(_ic_cap)
            except Exception:
                pass
        age_sex = st.text_input("Age/Gender", value="", key="age_sex")
        sel_nationality = st.selectbox("Nationality", ["Malaysian", "Foreigner"], key="sel_nationality")
        if sel_nationality == "Foreigner":
            txt_nationality_country = st.text_input("Specify Country / Nationality", value=st.session_state.get("txt_nationality_country", ""), key="txt_nationality_country")
        c_up1, c_up2 = st.columns(2)
        with c_up1:
            sel_upt_done = st.selectbox("UPT Done?", ["Not Applicable", "No", "Yes"], key="sel_upt_done")
            if sel_upt_done == "Yes":
                sel_upt_result = st.selectbox("UPT Result", ["Negative", "Positive"], key="sel_upt_result")
        with c_up2:
            sel_preg_status = st.selectbox("Pregnancy Status", ["Not Applicable", "Not Pregnant", "Pregnant"], key="sel_preg_status")
            if sel_preg_status == "Pregnant":
                txt_preg_pog = st.text_input("Gestation / POG", value=st.session_state.get("txt_preg_pog", ""), key="txt_preg_pog", placeholder="e.g. 24 weeks")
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

        p_acute_dm = st.checkbox("Acute DM Complication", key="chk_p_acute_dm")
        if p_acute_dm:
            st.multiselect(
                "Acute DM Complication Type",
                ["DKA", "Impending DKA", "Euglycemic DKA", "HHS", "Severe Hypoglycaemia"],
                default=[],
                key="mult_p_acute_dm_type"
            )
            _dm_sel = st.session_state.get("mult_p_acute_dm_type", []) or []
            if any("DKA" in x for x in _dm_sel):
                st.text_input("Precipitating Factor (Ppt factor)", value=st.session_state.get("txt_p_dka_ppt", ""), key="txt_p_dka_ppt", placeholder="e.g. Sepsis, missed insulin, ACS, infection")
            st.text_input("Acute DM Complication Remarks", value=st.session_state.get("txt_p_acute_dm_remarks", ""), key="txt_p_acute_dm_remarks")

        p_thyroid_emerg = st.checkbox("Thyroid Emergency", key="chk_p_thyroid_emerg")
        if p_thyroid_emerg:
            st.multiselect(
                "Thyroid Emergency Type",
                ["Thyroid storm", "Airway obstruction", "Severe hyperthyroidism", "Myxedema coma"],
                default=[],
                key="mult_p_thyroid_emerg_type"
            )
            st.text_input("Thyroid Emergency Remarks", value=st.session_state.get("txt_p_thyroid_remarks", ""), key="txt_p_thyroid_remarks")

        p_heart_block = st.checkbox("Heart Block", key="chk_p_heart_block")
        if p_heart_block:
            st.selectbox(
                "Heart Block Degree",
                ["Second degree", "Complete (3rd degree)", "Advanced degree"],
                key="sel_p_heart_block_type"
            )
            st.text_input("Heart Block Remarks (e.g. Mobitz type, TPM/PPM)", value=st.session_state.get("txt_p_heart_block_remarks", ""), key="txt_p_heart_block_remarks")

        p_tropical = st.checkbox("Tropical Diseases", key="chk_p_tropical")
        if p_tropical:
            st.multiselect(
                "Tropical Disease(s)",
                ["Leptospirosis", "Dengue fever", "Typhoid fever", "Malaria", "Melioidosis"],
                default=[],
                key="mult_p_tropical_type"
            )
            st.text_input("Tropical Disease Remarks", value=st.session_state.get("txt_p_tropical_remarks", ""), key="txt_p_tropical_remarks")

        p_haem_emerg = st.checkbox("Haematological / Oncological Emergencies", key="chk_p_haem_emerg")
        if p_haem_emerg:
            st.multiselect(
                "Haematological Emergency Type",
                ["TTP", "Hemolytic crisis", "Tumor lysis syndrome", "Hyperviscosity syndrome", "Hyperleucocytosis"],
                default=[],
                key="mult_p_haem_emerg_type"
            )
            st.text_input("Haematological Emergency Remarks", value=st.session_state.get("txt_p_haem_remarks", ""), key="txt_p_haem_remarks")

        p_agib = st.checkbox("Acute GI Bleed", key="chk_p_agib")
        if p_agib:
            st.selectbox(
                "GI Bleed Classification",
                ["UGIB (Primary)", "UGIB (Secondary)", "LGIB", "Unidentified"],
                key="sel_p_agib_type"
            )
            st.text_input("Likely Cause", value=st.session_state.get("txt_p_agib_cause", ""), key="txt_p_agib_cause", placeholder="e.g. Peptic ulcer, variceal, diverticular")
            st.text_input("Grading (e.g. Forrest / GBS / Rockall)", value=st.session_state.get("txt_p_agib_grade", ""), key="txt_p_agib_grade")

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
                _m_bcr = re.search(r"(\d+(?:\.\d+)?)", str(ckd_baseline or ""))
                if _m_bcr:
                    _bcr_val = float(_m_bcr.group(1))
                    if _bcr_val > 0:
                        _b_age = int(st.session_state.get("calc_pt_age", 0) or 0)
                        if _b_age <= 0:
                            _m_ag = re.search(r"(\d{1,3})", str(st.session_state.get("age_sex", "") or ""))
                            _b_age = int(_m_ag.group(1)) if _m_ag else 0
                        _b_gen = str(st.session_state.get("_ic_auto_gender", "") or st.session_state.get("age_sex", "")).lower()
                        _b_fem = ("f" in _b_gen and "male" not in _b_gen) or ("female" in _b_gen)
                        if _b_age >= 18:
                            _scr_mg = _bcr_val / 88.4
                            _kk = 0.7 if _b_fem else 0.9
                            _aa = -0.241 if _b_fem else -0.302
                            _mm = 1.012 if _b_fem else 1.0
                            _egfr21 = 142.0 * (min(_scr_mg / _kk, 1.0) ** _aa) * (max(_scr_mg / _kk, 1.0) ** -1.200) * (0.9938 ** _b_age) * _mm
                            _egfr21 = round(_egfr21, 1)
                            if _egfr21 >= 90:
                                _st_lbl = "Stage 1"
                            elif _egfr21 >= 60:
                                _st_lbl = "Stage 2"
                            elif _egfr21 >= 45:
                                _st_lbl = "Stage 3a"
                            elif _egfr21 >= 30:
                                _st_lbl = "Stage 3b"
                            elif _egfr21 >= 15:
                                _st_lbl = "Stage 4"
                            else:
                                _st_lbl = "Stage 5"
                            st.caption(f"Auto **2021 CKD-EPI eGFR**: **{_egfr21} mL/min/1.73m²** ({_st_lbl}) — Age {_b_age}, {'Female' if _b_fem else 'Male'}")
                        else:
                            st.caption("Enter Malaysian IC or Age in Tab 1 to auto-calculate 2021 CKD-EPI eGFR.")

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

    c_dyslip = st.checkbox("Dyslipidemia", key="chk_c_dyslip")
    if c_dyslip:
        st.text_input("Dyslipidemia Details (optional)", value=st.session_state.get("txt_c_dyslip_detail", ""), key="txt_c_dyslip_detail")

    c_obesity = st.checkbox("Obesity / Overweight", key="chk_c_obesity")
    if c_obesity:
        ob_c1, ob_c2 = st.columns(2)
        with ob_c1:
            st.text_input("BMI (kg/m²)", value=st.session_state.get("txt_c_ob_bmi", ""), key="txt_c_ob_bmi", placeholder="e.g. 32.5")
        with ob_c2:
            st.text_input("BW (kg)", value=st.session_state.get("txt_c_ob_bw", ""), key="txt_c_ob_bw", placeholder="e.g. 88")
        st.selectbox(
            "Weight / Obesity Classification",
            ["Overweight 1", "Overweight 2", "Overweight 3", "Obesity", "Morbid Obesity"],
            key="sel_c_ob_class"
        )

    c_oad = st.checkbox("Obstructive Airway Disease", key="chk_c_oad")
    if c_oad:
        st.text_input("Obstructive Airway Disease Details (e.g. Asthma, COPD)", value=st.session_state.get("txt_c_oad_detail", ""), key="txt_c_oad_detail")

    c_rad = st.checkbox("Restrictive Airway Disease", key="chk_c_rad")
    if c_rad:
        st.text_input("Restrictive Airway Disease Details (e.g. ILD, kyphoscoliosis)", value=st.session_state.get("txt_c_rad_detail", ""), key="txt_c_rad_detail")

    c_chd = st.checkbox("Congenital Heart Disease", key="chk_c_chd")
    if c_chd:
        st.text_input("Congenital HD Details (e.g. ASD, VSD, TOF)", value=st.session_state.get("txt_c_chd_detail", ""), key="txt_c_chd_detail")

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

    st.markdown("**ED Procedures & Thrombolysis**")
    c_edp1, c_edp2 = st.columns(2)
    with c_edp1:
        mult_ed_procedures = st.multiselect(
            "Any Procedure Done in ED?",
            ["CVL", "Dialysis catheter", "Pleural aspiration", "Pericardiocentesis"],
            default=[],
            key="mult_ed_procedures"
        )
        if mult_ed_procedures:
            txt_ed_proc_remarks = st.text_input(
                "ED Procedure Site / Remarks",
                value=st.session_state.get("txt_ed_proc_remarks", ""),
                key="txt_ed_proc_remarks",
                placeholder="e.g. Right IJC CVL, 300 mL straw-colored pleural aspirate"
            )
    with c_edp2:
        chk_ed_thrombolysis = st.checkbox("Thrombolysis Given in ED?", key="chk_ed_thrombolysis")
        if chk_ed_thrombolysis:
            sel_ed_thromb_ind = st.selectbox(
                "Thrombolysis Indication",
                ["STEMI", "Massive PE", "Acute Ischemic Stroke", "Other"],
                key="sel_ed_thromb_ind"
            )
            txt_ed_thromb_agent = st.text_input(
                "Agent / Dose / Time",
                value=st.session_state.get("txt_ed_thromb_agent", ""),
                key="txt_ed_thromb_agent",
                placeholder="e.g. IV Tenecteplase 40 mg at 02:15 (successful / failed)"
            )


    st.markdown("---")
    with st.expander("📈 NEWS2 Score (ED Acute Assessment — Auto-Retrieve & Auto-Calculate)", expanded=False):
        st.caption("Auto-retrieves live vitals from Tab 6 when available. Adjust any field below to score ED admission vitals.")
        _n2_rr_def = int(st.session_state.get("num_rr_min", 0) or 0)
        _n2_spo2_def = int(st.session_state.get("num_spo2_pct", 0) or 0)
        _n2_sbp_def = int(st.session_state.get("num_sbp_mmHg", 0) or 0)
        _n2_hr_def = int(st.session_state.get("num_hr_bpm", 0) or 0)
        _n2_fio2_def = int(st.session_state.get("num_fio2_pct", 0) or 0)
        _n2_loc_def = str(st.session_state.get("sel_gcs_loc", "") or "").lower()
        _n2_acvpu_idx = 1 if any(_w in _n2_loc_def for _w in ("intubated", "lethargy", "stupor", "drowsy", "unresponsive", "agitated")) else 0

        _nc1, _nc2, _nc3 = st.columns(3)
        with _nc1:
            n2_scale = st.selectbox("SpO2 Scale", ["Scale 1 (Standard)", "Scale 2 (Hypercapnic / Target 88–92%)"], key="sel_news2_scale")
            n2_rr = int(st.number_input("RR (/min)", min_value=0, max_value=80, value=_n2_rr_def, step=1, key="num_news2_rr"))
            n2_spo2 = int(st.number_input("SpO2 (%)", min_value=0, max_value=100, value=_n2_spo2_def, step=1, key="num_news2_spo2"))
        with _nc2:
            n2_o2 = st.selectbox("Air or Supplemental O2?", ["Air", "Supplemental O2"], index=(1 if _n2_fio2_def > 21 else 0), key="sel_news2_o2")
            n2_sbp = int(st.number_input("Systolic BP (mmHg)", min_value=0, max_value=300, value=_n2_sbp_def, step=1, key="num_news2_sbp"))
            n2_hr = int(st.number_input("Heart Rate (bpm)", min_value=0, max_value=300, value=_n2_hr_def, step=1, key="num_news2_hr"))
        with _nc3:
            n2_acvpu = st.selectbox("Consciousness (ACVPU)", ["Alert (A)", "Confusion / Voice / Pain / Unresponsive (C/V/P/U)"], index=_n2_acvpu_idx, key="sel_news2_acvpu")
            n2_temp = float(st.number_input("Temperature (°C)", min_value=0.0, max_value=45.0, value=float(st.session_state.get("num_news2_temp", 0.0) or 0.0), step=0.1, key="num_news2_temp"))

        _n2_pts = []
        # RR
        if n2_rr > 0:
            if n2_rr <= 8 or n2_rr >= 25:
                _n2_pts.append(("RR", 3))
            elif 21 <= n2_rr <= 24:
                _n2_pts.append(("RR", 2))
            elif 9 <= n2_rr <= 11:
                _n2_pts.append(("RR", 1))
            else:
                _n2_pts.append(("RR", 0))
        # SpO2
        if n2_spo2 > 0:
            if "Scale 2" in n2_scale:
                if n2_spo2 <= 83 or (n2_spo2 >= 97 and n2_o2 == "Supplemental O2"):
                    _n2_pts.append(("SpO2", 3))
                elif 84 <= n2_spo2 <= 85 or (95 <= n2_spo2 <= 96 and n2_o2 == "Supplemental O2"):
                    _n2_pts.append(("SpO2", 2))
                elif 86 <= n2_spo2 <= 87 or (93 <= n2_spo2 <= 94 and n2_o2 == "Supplemental O2"):
                    _n2_pts.append(("SpO2", 1))
                else:
                    _n2_pts.append(("SpO2", 0))
            else:
                if n2_spo2 <= 91:
                    _n2_pts.append(("SpO2", 3))
                elif 92 <= n2_spo2 <= 93:
                    _n2_pts.append(("SpO2", 2))
                elif 94 <= n2_spo2 <= 95:
                    _n2_pts.append(("SpO2", 1))
                else:
                    _n2_pts.append(("SpO2", 0))
        # O2
        _n2_pts.append(("O2", 2 if n2_o2 == "Supplemental O2" else 0))
        # SBP
        if n2_sbp > 0:
            if n2_sbp <= 90 or n2_sbp >= 220:
                _n2_pts.append(("SBP", 3))
            elif 91 <= n2_sbp <= 100:
                _n2_pts.append(("SBP", 2))
            elif 101 <= n2_sbp <= 110:
                _n2_pts.append(("SBP", 1))
            else:
                _n2_pts.append(("SBP", 0))
        # HR
        if n2_hr > 0:
            if n2_hr <= 40 or n2_hr >= 131:
                _n2_pts.append(("HR", 3))
            elif 111 <= n2_hr <= 130:
                _n2_pts.append(("HR", 2))
            elif (41 <= n2_hr <= 50) or (91 <= n2_hr <= 110):
                _n2_pts.append(("HR", 1))
            else:
                _n2_pts.append(("HR", 0))
        # ACVPU
        _n2_pts.append(("ACVPU", 0 if n2_acvpu.startswith("Alert") else 3))
        # Temp
        if n2_temp > 0:
            if n2_temp <= 35.0:
                _n2_pts.append(("Temp", 3))
            elif n2_temp >= 39.1:
                _n2_pts.append(("Temp", 2))
            elif (35.1 <= n2_temp <= 36.0) or (38.1 <= n2_temp <= 39.0):
                _n2_pts.append(("Temp", 1))
            else:
                _n2_pts.append(("Temp", 0))

        _n2_total = sum(p for _, p in _n2_pts)
        _n2_has_3 = any(p == 3 for _, p in _n2_pts)
        if _n2_total >= 7:
            _n2_risk = "High Clinical Risk (≥7) — Urgent/emergency response"
        elif _n2_total >= 5:
            _n2_risk = "Medium Clinical Risk (5–6) — Urgent review"
        elif _n2_has_3:
            _n2_risk = "Low–Medium Risk (single score of 3) — Urgent ward review"
        else:
            _n2_risk = "Low Clinical Risk (0–4)"
        st.session_state["news2_score"] = _n2_total
        st.session_state["news2_risk"] = _n2_risk
        st.metric("NEWS2 Score", f"{_n2_total} / 20", delta=_n2_risk)
        st.caption("Breakdown: " + " | ".join(f"{lbl}={pt}" for lbl, pt in _n2_pts))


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
        if st.session_state.get("_pending_tab4_dates"):
            for _dk, _dv in st.session_state.pop("_pending_tab4_dates").items():
                st.session_state[_dk] = _dv
        dt_adm = st.date_input("Admission Date", value=st.session_state.get("adm_date"), format="DD/MM/YYYY", key="lbl_adm_date")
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

    if st.session_state.get("_pending_lab_col_count"):
        st.session_state["num_lab_cols"] = min(10, max(5, int(st.session_state.pop("_pending_lab_col_count"))))
    num_lab_cols = int(st.number_input(
        "Lab date columns shown (auto-expands to 10 when AI scans >5 dates)",
        min_value=5,
        max_value=10,
        value=int(st.session_state.get("num_lab_cols", 5) or 5),
        step=1,
        key="num_lab_cols"
    ))
    _all_lab_date_strs = [date_adm_str, date_mid1_str, date_mid2_str, date_mid3_str, date_dis_str]
    if num_lab_cols > 5:
        _extra_dcols = st.columns(num_lab_cols - 5)
        for _ei in range(6, num_lab_cols + 1):
            with _extra_dcols[_ei - 6]:
                _edt = st.date_input(f"Date #{_ei}", value=None, format="DD/MM/YYYY", key=f"lbl_extra{_ei}_date")
                _all_lab_date_strs.append(_edt.strftime("%d/%m/%Y") if _edt else f"Day {_ei}")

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

    with st.expander("📋 Quick-Paste ABG Parser (from iPhone Live Text / Google Lens / EHR)", expanded=False):
        st.caption("Copy text from an ABG photo using iPhone Live Text or Android Google Lens, paste below, pick the ABG column (#1–#10), and click **Parse ABG**.")
        qp_col1, qp_col2 = st.columns([3, 1])
        with qp_col1:
            txt_qp_abg = st.text_area("Paste ABG text here", key="txt_qp_abg", height=90, placeholder="e.g. FiO2 60% pH 7.28 pCO2 52 pO2 88 HCO3 22 BE -3.4 Lac 2.8")
        with qp_col2:
            sel_qp_abg_col = st.selectbox("Target ABG #", [f"ABG #{i}" for i in range(1, 11)], key="sel_qp_abg_col")
            if st.button("⚡ Parse ABG", key="btn_parse_qp_abg"):
                _raw = str(st.session_state.get("txt_qp_abg", "") or "")
                _cidx = int(sel_qp_abg_col.split("#")[1])
                _txt = _raw.replace("pCO,", "pCO2").replace("pOz", "pO2").replace("pO,(T)", "pO2(T)").replace("pO,", "pO2")
                _txt = _txt.replace("cHCO,", "cHCO3").replace("HCO,", "HCO3").replace("−", "-")
                _txt = re.sub(r"(\d)\.\s+(\d)", r"\1.\2", _txt)
                _parsed_map = {}

                def _nums_in_sec(_sp, _ep=None):
                    _ms = re.search(_sp, _txt, flags=re.IGNORECASE | re.DOTALL)
                    if not _ms:
                        return []
                    _chunk = _txt[_ms.end():]
                    if _ep:
                        _me = re.search(_ep, _chunk, flags=re.IGNORECASE)
                        if _me:
                            _chunk = _chunk[:_me.start()]
                    return re.findall(r"[-+]?\d+(?:\.\d+)?", _chunk)

                # Radiometer ABL / iPhone Live Text column-block support
                _ab_nums = _nums_in_sec(r"Acid-?base\s+status.*?cHCO3[^\n]*", r"\Z")
                if len(_ab_nums) >= 2:
                    _parsed_map["txt_abg_be"] = _ab_nums[0]
                    _parsed_map["txt_abg_hco3"] = _ab_nums[1]

                _met_nums = _nums_in_sec(r"Metabolite\s+values", r"Temperature-?corrected|Oxygen\s+status|Acid-?base")
                if len(_met_nums) >= 2:
                    _parsed_map["txt_abg_lac"] = _met_nums[1]

                _m_pot = re.search(r"(\d+(?:\.\d+)?)\s*\*?\s*mmHg\s*\n\s*pO2\s*\(\s*T\s*\)", _txt, flags=re.IGNORECASE)
                if _m_pot:
                    _parsed_map["txt_abg_pao2"] = _m_pot.group(1)

                _patterns = {
                    "txt_abg_fio2": r"(?:fio2|fi02)\s*[:=]?\s*(\d+(?:\.\d+)?)",
                    "txt_abg_ph": r"(?:pH\s*\(\s*T\s*\)|\bpH\b)\s*[:=]?\s*(6\.\d+|7\.\d+|8\.\d+)",
                    "txt_abg_paco2": r"(?:pCO2\s*\(\s*T\s*\)|paCO2|pCO2)\s*[:=]?\s*(\d+(?:\.\d+)?)",
                    "txt_abg_pao2": r"(?:pO2\s*\(\s*T\s*\)|paO2|pO2)\s*[:=]?\s*(\d+(?:\.\d+)?)",
                    "txt_abg_hco3": r"(?:c?HCO3-?\s*(?:\([^)]*\))?c?)\s*[:=]?\s*([-+]?\d+(?:\.\d+)?)",
                    "txt_abg_be": r"(?:c?Base\s*\([^)]*\)\s*c?|\bBE\b|base\s*excess)\s*[:=]?\s*([-+]?\d+(?:\.\d+)?)",
                    "txt_abg_lac": r"(?:c?Lactate|c?Lac)\s*[:=]?\s*(\d+(?:\.\d+)?)",
                }
                for _kp, _pat in _patterns.items():
                    if _kp not in _parsed_map:
                        _m = re.search(_pat, _txt, flags=re.IGNORECASE)
                        if _m:
                            _parsed_map[_kp] = _m.group(1)

                if not all(_k in _parsed_map for _k in ("txt_abg_ph", "txt_abg_paco2", "txt_abg_pao2")):
                    _bg_all = re.findall(r"\b(6\.\d{2,3}|7\.\d{2,3}|8\.\d{2,3})\b", _txt)
                    if _bg_all and "txt_abg_ph" not in _parsed_map:
                        _parsed_map["txt_abg_ph"] = _bg_all[0]
                    if "txt_abg_ph" in _parsed_map:
                        _m_seq = re.search(re.escape(_parsed_map["txt_abg_ph"]) + r"[^\d]{1,20}(\d+(?:\.\d+)?)[^\d]{1,20}(\d+(?:\.\d+)?)", _txt)
                        if _m_seq:
                            _parsed_map.setdefault("txt_abg_paco2", _m_seq.group(1))
                            _parsed_map.setdefault("txt_abg_pao2", _m_seq.group(2))

                _found = []
                for _kp, _val in _parsed_map.items():
                    st.session_state[f"{_kp}_{_cidx}"] = _val
                    st.session_state.setdefault("stored_abg_data", {})[f"{_kp}_{_cidx}"] = _val
                    _found.append(f"{_kp.replace('txt_abg_', '').upper()}={_val}")
                if _found:
                    st.session_state["draft_restore_version"] = int(st.session_state.get("draft_restore_version", 0) or 0) + 1
                    st.success(f"Filled {sel_qp_abg_col}: " + ", ".join(_found))
                    st.rerun()
                else:
                    st.warning("No matching ABG values found. Try format: pH 7.35 pCO2 40 pO2 90 HCO3 24 BE -1 Lac 1.5")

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

    with st.expander("🤖 AI Photo Scanner (Gemini Vision — Handwritten Charts, ABG & C&S)", expanded=False):
        st.caption("Reads handwritten investigation charts, ABG slips, LIS tables, and C&S reports directly from a photo into Tab 4. Requires `GEMINI_API_KEY` in Streamlit Secrets and `google-genai` in `requirements.txt`. Always crop/cover patient name & IC before uploading, and verify flagged digits.")
        if st.session_state.get("_ai_scan_msg"):
            _msg_kind, _msg_txt = st.session_state.pop("_ai_scan_msg")
            if _msg_kind == "success":
                st.success(_msg_txt)
            elif _msg_kind == "warning":
                st.warning(_msg_txt)
            else:
                st.info(_msg_txt)

        _ai_key = ""
        try:
            _ai_key = str(st.secrets.get("GEMINI_API_KEY", "") or "").strip()
        except Exception:
            _ai_key = ""
        if not _ai_key:
            import os as _os_ai
            _ai_key = str(_os_ai.environ.get("GEMINI_API_KEY", "") or "").strip()

        _ai_c1, _ai_c2 = st.columns([1.2, 1.8])
        with _ai_c1:
            _ai_mode = st.selectbox(
                "Photo Type",
                ["Lab Investigation Chart / LIS Table", "ABG / VBG Printout", "Culture & Sensitivity (C&S) Report"],
                key="sel_ai_scan_mode"
            )
            if _ai_mode == "Lab Investigation Chart / LIS Table":
                _ai_lab_target = st.selectbox(
                    "Fill into Tab 4 Column",
                    ["All Columns (auto-expands up to 10)"] + [f"{_di}: {_all_lab_date_strs[_di - 1]}" for _di in range(1, num_lab_cols + 1)],
                    key="sel_ai_lab_target"
                )
                _ai_date_hint = st.text_input(
                    "Which date(s) to read (optional)",
                    value="",
                    key="txt_ai_date_hint",
                    placeholder="e.g. 22/12, 24/12, 25/12, 28/12, 29/12 (or leave blank)"
                )
            elif _ai_mode == "ABG / VBG Printout":
                _ai_abg_target = st.selectbox(
                    "Fill into ABG #",
                    [f"ABG #{_i}" for _i in range(1, 11)],
                    key="sel_ai_abg_target"
                )
            else:
                _ai_cs_target = st.selectbox(
                    "Fill into C&S Row",
                    ["Auto-match by Specimen"] + [f"Row #{_i}" for _i in range(1, 11)],
                    key="sel_ai_cs_target"
                )

        with _ai_c2:
            _ai_photo = st.file_uploader(
                "Upload photo (JPG / PNG)",
                type=["png", "jpg", "jpeg"],
                key="fu_ai_vision_photo"
            )
            if _ai_photo is not None:
                st.image(_ai_photo, caption=_ai_photo.name, use_container_width=True)

        if st.button("✨ Extract with AI", key="btn_ai_vision_extract", disabled=(_ai_photo is None)):
            if not _ai_key:
                st.error("GEMINI_API_KEY is not set yet. Add `GEMINI_API_KEY = \"your_key\"` in Streamlit Cloud → App Settings → Secrets.")
            else:
                try:
                    import json as _json_ai
                    from google import genai as _genai_mod
                    from google.genai import types as _genai_types

                    _img_bytes = _ai_photo.getvalue()
                    _mime = _ai_photo.type or "image/jpeg"
                    _client = _genai_mod.Client(api_key=_ai_key)

                    if _ai_mode == "Lab Investigation Chart / LIS Table":
                        _is_all_cols = _ai_lab_target.startswith("All Columns")
                        if _is_all_cols:
                            _hint_txt = (
                                f"Prioritize these dates/columns (in order, up to 10): {_ai_date_hint}."
                                if _ai_date_hint.strip()
                                else "Pick up to 10 filled date columns in chronological order (earliest to latest)."
                            )
                            _prompt = (
                                "Extract MULTIPLE date columns of laboratory values from this medical chart/table image into STRICT JSON only (no markdown, no explanation). "
                                + _hint_txt + " "
                                "Ignore patient identifiers (name, IC, RN). Strip (H)/(L)/* flags. "
                                "Return JSON with this exact shape: "
                                "{\"columns\": [{\"date\": \"DD/MM/YYYY\", \"values\": { ... }, \"abg\": { ... }}], \"uncertain\": [\"short note\"]}. "
                                "Inside each 'values' object, use ONLY these keys when present (strings, omit missing keys): "
                                "hb, hct, wcc, lymp, plt, urea, creat, na, k, cl, mg, po4, ca___alb_ca (prefer corrected Ca if shown), "
                                "alt, ast, bilirubin (total bilirubin), alk_phos, albumin, coag (e.g. 'PT 10.7 / INR 1 / aPTT 28.2'), "
                                "crp, troponin, nt_probnp, lactate, procalcitonin___d_dimer, ck, ldh. "
                                "If ABG/VBG rows are also visible for that date column, include them in 'abg' using ONLY: fio2, ph, pao2, paco2, hco3, be, lac (numeric strings, omit missing)."
                            )
                        else:
                            _hint_txt = f"Read the column for date/label: {_ai_date_hint}." if _ai_date_hint.strip() else "Read the latest/rightmost filled column with results."
                            _prompt = (
                                "Extract laboratory values from this medical chart/table image into STRICT JSON only (no markdown, no explanation). "
                                + _hint_txt + " "
                                "Ignore patient identifiers (name, IC, RN). Strip (H)/(L)/* flags. "
                                "Use ONLY these keys when present (strings, omit missing keys): "
                                "hb, hct, wcc, lymp, plt, urea, creat, na, k, cl, mg, po4, ca___alb_ca (prefer corrected Ca if shown), "
                                "alt, ast, bilirubin (total bilirubin), alk_phos, albumin, coag (e.g. 'PT 10.7 / INR 1 / aPTT 28.2'), "
                                "crp, troponin, nt_probnp, lactate, procalcitonin___d_dimer, ck, ldh. "
                                "Also include key 'uncertain' as a list of short strings naming any handwritten digits you are unsure about."
                            )
                    elif _ai_mode == "ABG / VBG Printout":
                        _prompt = (
                            "Extract blood gas values from this ABG/VBG image into STRICT JSON only (no markdown, no explanation). "
                            "Ignore patient identifiers. Use ONLY these keys when present (numeric strings without units): "
                            "fio2, ph, pao2, paco2, hco3, be, lac. "
                            "Also include key 'uncertain' as a list of short strings for any unclear digits."
                        )
                    else:
                        _prompt = (
                            "Extract microbiology culture & sensitivity findings from this image into STRICT JSON only (no markdown, no explanation). "
                            "Ignore patient identifiers. Use ONLY these keys (strings): "
                            "spec (specimen type), date (collection date DD/MM/YYYY or DD/MM), org (organism name or 'No Growth (NG)'), "
                            "abx (formatted as 'S: drug1, drug2 | I: drug3 | R: drug4, drug5' omitting empty groups). "
                            "Also include key 'uncertain' as a list of short strings for any unclear items."
                        )

                    with st.spinner("Reading photo with Gemini Vision..."):
                        _resp = _client.models.generate_content(
                            model="gemini-3.5-flash-lite",
                            contents=[
                                _genai_types.Part.from_bytes(data=_img_bytes, mime_type=_mime),
                                _prompt,
                            ],
                        )

                    _raw_out = str(_resp.text or "").strip()
                    _raw_out = re.sub(r"^```(?:json)?\s*", "", _raw_out, flags=re.IGNORECASE)
                    _raw_out = re.sub(r"\s*```$", "", _raw_out).strip()
                    _data = _json_ai.loads(_raw_out)
                    _uncertain = _data.pop("uncertain", []) if isinstance(_data, dict) else []
                    if not isinstance(_uncertain, list):
                        _uncertain = []

                    _filled = []
                    if _ai_mode == "Lab Investigation Chart / LIS Table":
                        _allowed = {
                            "hb", "hct", "wcc", "lymp", "plt", "urea", "creat", "na", "k", "cl",
                            "mg", "po4", "ca___alb_ca", "alt", "ast", "bilirubin", "alk_phos",
                            "albumin", "coag", "crp", "troponin", "nt_probnp", "lactate",
                            "procalcitonin___d_dimer", "ck", "ldh"
                        }
                        if _ai_lab_target.startswith("All Columns") and isinstance(_data.get("columns"), list):
                            _date_wkeys = [
                                "lbl_adm_date", "lbl_mid1_date", "lbl_mid2_date", "lbl_mid3_date", "lbl_dis_date",
                                "lbl_extra6_date", "lbl_extra7_date", "lbl_extra8_date", "lbl_extra9_date", "lbl_extra10_date"
                            ]
                            _pending_dates = {}
                            _cols_list = _data.get("columns", [])[:10]
                            if len(_cols_list) > num_lab_cols:
                                st.session_state["_pending_lab_col_count"] = len(_cols_list)
                            _def_year = (st.session_state.get("adm_date") or datetime.date.today()).year
                            for _ci, _cobj in enumerate(_cols_list, start=1):
                                if not isinstance(_cobj, dict):
                                    continue
                                _dstr = str(_cobj.get("date", "") or "").strip()
                                _cvals = _cobj.get("values", {})
                                if not isinstance(_cvals, dict):
                                    continue
                                _md_dt = re.search(r"(\d{1,2})[/\-](\d{1,2})(?:[/\-](\d{2,4}))?", _dstr)
                                if _md_dt:
                                    try:
                                        _dd_i = int(_md_dt.group(1))
                                        _mm_i = int(_md_dt.group(2))
                                        _yy_raw = _md_dt.group(3)
                                        if _yy_raw:
                                            _yy_i = int(_yy_raw)
                                            if _yy_i < 100:
                                                _yy_i += 2000
                                        else:
                                            _yy_i = _def_year
                                        _pending_dates[_date_wkeys[_ci - 1]] = datetime.date(_yy_i, _mm_i, _dd_i)
                                    except Exception:
                                        pass
                                _cnt_c = 0
                                for _k, _v in _cvals.items():
                                    if _k in _allowed and str(_v).strip():
                                        st.session_state[f"sel_{_k}_d{_ci}"] = str(_v).strip()
                                        _cnt_c += 1
                                _cabg = _cobj.get("abg", {})
                                _abg_key_map = {
                                    "fio2": "txt_abg_fio2", "ph": "txt_abg_ph", "pao2": "txt_abg_pao2",
                                    "paco2": "txt_abg_paco2", "hco3": "txt_abg_hco3", "be": "txt_abg_be",
                                    "lac": "txt_abg_lac"
                                }
                                _cnt_abg = 0
                                if isinstance(_cabg, dict):
                                    for _ak, _av in _cabg.items():
                                        if _ak in _abg_key_map and str(_av).strip():
                                            _ask = _abg_key_map[_ak]
                                            _asv = str(_av).strip()
                                            st.session_state[f"{_ask}_{_ci}"] = _asv
                                            st.session_state.setdefault("stored_abg_data", {})[f"{_ask}_{_ci}"] = _asv
                                            _cnt_abg += 1
                                if _cnt_c or _cnt_abg:
                                    _lbl_d = _dstr if _dstr else f"Col {_ci}"
                                    _part_msg = f"Col {_ci} ({_lbl_d}): {_cnt_c} lab"
                                    if _cnt_abg:
                                        _part_msg += f" + {_cnt_abg} ABG"
                                    _filled.append(_part_msg)
                            if _pending_dates:
                                st.session_state["_pending_tab4_dates"] = _pending_dates
                        else:
                            _tcol = int(_ai_lab_target.split(":")[0].strip()) if not _ai_lab_target.startswith("All Columns") else 1
                            for _k, _v in _data.items():
                                if _k in _allowed and str(_v).strip():
                                    st.session_state[f"sel_{_k}_d{_tcol}"] = str(_v).strip()
                                    _filled.append(f"{_k.upper()}={str(_v).strip()}")
                    elif _ai_mode == "ABG / VBG Printout":
                        _aidx = int(_ai_abg_target.split("#")[1])
                        _abg_map = {
                            "fio2": "txt_abg_fio2", "ph": "txt_abg_ph", "pao2": "txt_abg_pao2",
                            "paco2": "txt_abg_paco2", "hco3": "txt_abg_hco3", "be": "txt_abg_be",
                            "lac": "txt_abg_lac"
                        }
                        for _k, _v in _data.items():
                            if _k in _abg_map and str(_v).strip():
                                _sk = _abg_map[_k]
                                _sv = str(_v).strip()
                                st.session_state[f"{_sk}_{_aidx}"] = _sv
                                st.session_state.setdefault("stored_abg_data", {})[f"{_sk}_{_aidx}"] = _sv
                                _filled.append(f"{_k.upper()}={_sv}")
                    else:
                        _sp_txt = str(_data.get("spec", "") or "").strip()
                        _sp_low = _sp_txt.lower()
                        if _ai_cs_target == "Auto-match by Specimen":
                            if "peri-cvl" in _sp_low or "peri cvl" in _sp_low or "tip" in _sp_low:
                                _crow = 7
                            elif "cvl lumen" in _sp_low or "lumen" in _sp_low:
                                _crow = 8
                            elif "blood" in _sp_low:
                                _crow = 1 if not st.session_state.get("txt_cs_org_1", "") else 2
                            elif "tracheal" in _sp_low or "trachael" in _sp_low or "ta" in _sp_low or "eta" in _sp_low:
                                _crow = 4
                            elif "bal" in _sp_low:
                                _crow = 5
                            elif "sputum" in _sp_low:
                                _crow = 3
                            elif "urine" in _sp_low:
                                _crow = 6
                            elif any(_w in _sp_low for _w in ["wound", "swab", "pus"]):
                                _crow = 9
                            else:
                                _crow = 10
                        else:
                            _crow = int(_ai_cs_target.split("#")[1])
                        if _sp_txt and (_ai_cs_target != "Auto-match by Specimen" or not st.session_state.get(f"txt_cs_spec_{_crow}", "")):
                            st.session_state[f"txt_cs_spec_{_crow}"] = _sp_txt
                            _filled.append(f"Spec={_sp_txt}")
                        for _ck, _sk in [("date", "txt_cs_date"), ("org", "txt_cs_org"), ("abx", "txt_cs_abx")]:
                            _cv = str(_data.get(_ck, "") or "").strip()
                            if _cv:
                                st.session_state[f"{_sk}_{_crow}"] = _cv
                                _filled.append(f"{_ck.upper()}={_cv}")

                    if _filled:
                        st.session_state["draft_restore_version"] = int(st.session_state.get("draft_restore_version", 0) or 0) + 1
                        _summary = "AI filled: " + ", ".join(_filled)
                        if _uncertain:
                            _summary += " — Verify: " + ", ".join(str(_u) for _u in _uncertain)
                            st.session_state["_ai_scan_msg"] = ("warning", _summary)
                        else:
                            st.session_state["_ai_scan_msg"] = ("success", _summary)
                        st.rerun()
                    else:
                        st.warning("No matching values were extracted from this photo. Try cropping closer to the results table.")
                except ImportError:
                    st.error("Package `google-genai` is not installed. Add `google-genai` to `requirements.txt` and redeploy.")
                except Exception as _ai_err:
                    st.error(f"Could not extract from photo: {_ai_err}")

    with st.expander("📋 Quick-Paste Lab Parser (from EHR / LIS Table / Live Text)", expanded=False):
        st.caption("Paste lab results from your LIS/EHR trend table or iPhone Live Text / Google Lens. Flags like (H), (L), or * are stripped automatically. Use Source Column # to pick which date column (1 = leftmost/latest, 2 = 2nd, etc.) from a wide trend table.")
        qpl_col1, qpl_col2 = st.columns([3, 1])
        with qpl_col1:
            txt_qp_lab = st.text_area(
                "Paste lab text here",
                key="txt_qp_lab",
                height=120,
                placeholder="e.g.\nWBC 8.0 8.3 9.4\nHB 9.0 (L) 8.8 (L) 8.6 (L)\nHCT 26.7 (L) 25.0 (L)\nPLT 166 171\nUrea 19.2 Creat 223 Na 131 K 4.6 CRP 9.1"
            )
        with qpl_col2:
            _lab_col_opts = [f"{_di}: {_all_lab_date_strs[_di - 1]}" for _di in range(1, num_lab_cols + 1)]
            sel_qp_lab_col = st.selectbox("Target Column", _lab_col_opts, key="sel_qp_lab_col")
            num_qp_lab_src_col = st.number_input(
                "Source Col # (in pasted table)",
                min_value=1,
                max_value=30,
                value=1,
                step=1,
                key="num_qp_lab_src_col",
                help="1 = first/leftmost number after each label, 2 = second, etc. Single-value rows always use their only value."
            )
            if st.button("⚡ Parse Labs", key="btn_parse_qp_lab"):
                _lraw = str(st.session_state.get("txt_qp_lab", "") or "")
                _lidx = int(sel_qp_lab_col.split(":")[0].strip())
                _src_col = int(num_qp_lab_src_col)
                # Normalize OCR/EHR markers and flags like (H), (L), (HH), (LL), (*)
                _ltxt = _lraw.replace("−", "-")
                _ltxt = re.sub(r"\(\s*(?:HH|LL|H|L|\*|high|low)\s*\)", "", _ltxt, flags=re.IGNORECASE)
                _ltxt = re.sub(r"(\d)\.\s+(\d)", r"\1.\2", _ltxt)
                _ltxt = _ltxt.replace("*", " ")

                def _pick_lab_val(_lbl_pat, _text, _col_n):
                    # Capture consecutive numeric tokens after the label until the next label/newline
                    _full_pat = _lbl_pat + r"\s*[:=]?\s*([\d\s\.\t,]+)"
                    _m = re.search(_full_pat, _text, flags=re.IGNORECASE)
                    if not _m:
                        return None
                    _nums = re.findall(r"\d+(?:\.\d+)?", _m.group(1))
                    if not _nums:
                        return None
                    _pick_i = min(_col_n - 1, len(_nums) - 1)
                    return _nums[_pick_i]

                _lab_parsed = {}
                _lab_label_pats = [
                    ("wcc", r"(?<![A-Za-z])(?:WBC|WCC|TWBC|Total\s*WCC)(?![A-Za-z])"),
                    ("hb", r"(?<![A-Za-z])(?:HB|Hb|Hgb|Haemoglobin|Hemoglobin)(?![A-Za-z])"),
                    ("hct", r"(?<![A-Za-z])(?:HCT|Hct|PCV|Haematocrit|Hematocrit)(?![A-Za-z])"),
                    ("plt", r"(?<![A-Za-z])(?:PLT|Plt|Platelet|Platelets)(?![A-Za-z])"),
                    ("urea", r"(?<![A-Za-z])(?:Urea|UREA|BUN)(?![A-Za-z])"),
                    ("creat", r"(?<![A-Za-z])(?:Creatinine|CREATININE|Creat|CREAT|Cr)(?![A-Za-z])"),
                    ("na", r"(?<![A-Za-z])(?:Na\+?|Sodium)(?![A-Za-z])"),
                    ("k", r"(?<![A-Za-z])(?:K\+?|Potassium)(?![A-Za-z])"),
                    ("cl", r"(?<![A-Za-z])(?:Cl-?|Chloride)(?![A-Za-z])"),
                    ("mg", r"(?<![A-Za-z])(?:Mg2?\+?|Magnesium)(?![A-Za-z])"),
                    ("po4", r"(?<![A-Za-z])(?:PO4-?|Phosphate|Phos|Phosphorus)(?![A-Za-z])"),
                    ("ca___alb_ca", r"(?<![A-Za-z])(?:Corr(?:ected)?\s*Ca2?\+?|Alb[-\s]?Ca|cCa2?\+?|Calcium|Ca2?\+?)(?![A-Za-z])"),
                    ("alt", r"(?<![A-Za-z])(?:ALT|SGPT)(?![A-Za-z])"),
                    ("ast", r"(?<![A-Za-z])(?:AST|SGOT)(?![A-Za-z])"),
                    ("bilirubin", r"(?<![A-Za-z])(?:T\.?\s*Bil(?:irubin)?|Total\s*Bil(?:irubin)?|TBil|Bilirubin|Bil)(?![A-Za-z])"),
                    ("alk_phos", r"(?<![A-Za-z])(?:Alk\s*Phos|ALP)(?![A-Za-z])"),
                    ("albumin", r"(?<![A-Za-z])(?:Albumin|Alb)(?![A-Za-z])"),
                    ("crp", r"(?<![A-Za-z])(?:CRP|C-Reactive\s*Protein)(?![A-Za-z])"),
                    ("troponin", r"(?<![A-Za-z])(?:hs-?Trop(?:onin)?(?:\s*[IT])?|Troponin(?:\s*[IT])?|Trop(?:\s*[IT])?)(?![A-Za-z])"),
                    ("nt_probnp", r"(?<![A-Za-z])(?:NT-?proBNP|proBNP|BNP)(?![A-Za-z])"),
                    ("lactate", r"(?<![A-Za-z])(?:Lactate|Lac)(?![A-Za-z])"),
                    ("ck", r"(?<![A-Za-z])(?:CK|CPK|Creatine\s*Kinase)(?![A-Za-z])"),
                    ("ldh", r"(?<![A-Za-z])(?:LDH|Lactate\s*Dehydrogenase)(?![A-Za-z])"),
                ]
                for _pk, _lpat in _lab_label_pats:
                    _val = _pick_lab_val(_lpat, _ltxt, _src_col)
                    if _val is not None:
                        _lab_parsed[_pk] = _val

                # Lymphocytes: support LY# and LY%
                _ly_abs = _pick_lab_val(r"(?<![A-Za-z])(?:LY#|LYM#|Lymph(?:ocytes?)?\s*#)(?![A-Za-z])", _ltxt, _src_col)
                _ly_pct = _pick_lab_val(r"(?<![A-Za-z])(?:LY%|LYM%|Lymph(?:ocytes?)?\s*%)(?![A-Za-z])", _ltxt, _src_col)
                if _ly_abs and _ly_pct:
                    _lab_parsed["lymp"] = f"{_ly_abs} ({_ly_pct}%)"
                elif _ly_abs:
                    _lab_parsed["lymp"] = _ly_abs
                elif _ly_pct:
                    _lab_parsed["lymp"] = f"{_ly_pct}%"

                # Coagulation: combine PT / aPTT / INR if any present
                _coag_parts = []
                for _clbl, _cpat in [
                    ("PT", r"(?<![A-Za-z])PT(?![A-Za-z])"),
                    ("aPTT", r"(?<![A-Za-z])a?PTT(?![A-Za-z])"),
                    ("INR", r"(?<![A-Za-z])INR(?![A-Za-z])"),
                ]:
                    _cv = _pick_lab_val(_cpat, _ltxt, _src_col)
                    if _cv is not None:
                        _coag_parts.append(f"{_clbl} {_cv}")
                if _coag_parts:
                    _lab_parsed["coag"] = " / ".join(_coag_parts)

                # Procalcitonin / D-Dimer
                _pct_v = _pick_lab_val(r"(?<![A-Za-z])(?:PCT|Procalcitonin)(?![A-Za-z])", _ltxt, _src_col)
                _dd_v = _pick_lab_val(r"(?<![A-Za-z])(?:D-?Dimer)(?![A-Za-z])", _ltxt, _src_col)
                _pd_parts = []
                if _pct_v is not None:
                    _pd_parts.append(f"PCT {_pct_v}")
                if _dd_v is not None:
                    _pd_parts.append(f"D-Dimer {_dd_v}")
                if _pd_parts:
                    _lab_parsed["procalcitonin___d_dimer"] = " / ".join(_pd_parts)

                _lfound = []
                for _pk, _lv in _lab_parsed.items():
                    st.session_state[f"sel_{_pk}_d{_lidx}"] = _lv
                    _lfound.append(f"{_pk.upper()}={_lv}")
                if _lfound:
                    st.session_state["draft_restore_version"] = int(st.session_state.get("draft_restore_version", 0) or 0) + 1
                    st.success(f"Filled {sel_qp_lab_col} (from col #{_src_col}): " + ", ".join(_lfound))
                    st.rerun()
                else:
                    st.warning("No matching lab values found. Try pasting rows like: WBC 8.0 / HB 9.0 (L) / PLT 166 / Urea 19.2 Creat 223")

    lab_params = [
        ("Hb", "g/dL"), ("Hct", "%"), ("Wcc", "x10^9/L"), ("Lymp", "% / count"), ("Plt", "x10^9/L"),
        ("Urea", "mmol/L"), ("Creat", "umol/L"), ("Na", "mmol/L"), ("K", "mmol/L"), ("Cl", "mmol/L"),
        ("Mg", "mmol/L"), ("PO4", "mmol/L"), ("Ca / Alb-Ca", "mmol/L"), ("ALT", "U/L"), ("AST", "U/L"),
        ("Bilirubin", "umol/L"), ("Alk Phos", "U/L"), ("Albumin", "g/L"), ("Coag", "PT/aPTT/INR"),
        ("CRP", "mg/L"), ("Troponin", "ng/L"), ("NT-proBNP", "pg/mL"), ("Lactate", "mmol/L"),
        ("Procalcitonin / D-Dimer", "ng/mL"), ("CK", "U/L"), ("LDH", "U/L")
    ]
 
            
    lab_inputs = {}
    
    if entry_mode == "📱 Mobile Touch Grid (Scrollable Spreadsheet - Best for Phones)":
        st.caption(
            "Enter serial values across columns for each lab parameter.")
        
        if pd is not None:
            cfg_labs = {
                "Parameter": st.column_config.TextColumn("Parameter", disabled=True),
                "Unit": st.column_config.TextColumn("Unit", disabled=True),
            }
            for _ci in range(1, num_lab_cols + 1):
                cfg_labs[f"Col{_ci}"] = st.column_config.TextColumn(_all_lab_date_strs[_ci - 1])

            lab_rows = []

            for item in lab_params:
                p, u = _get_p_u(item)
                p_key = (
                    p.lower()
                    .replace("/", "_")
                    .replace(" ", "_")
                    .replace("-", "_")
                )
                _lr = {"Parameter": p, "Unit": u}
                for _ci in range(1, num_lab_cols + 1):
                    _lr[f"Col{_ci}"] = st.session_state.get(f"sel_{p_key}_d{_ci}", "")
                lab_rows.append(_lr)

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
                for i in range(1, num_lab_cols + 1):
                    val = row.get(f"Col{i}", "")
                    val = "" if pd.isna(val) else str(val)
                    st.session_state[f"sel_{p_key}_d{i}"] = val
                    values.append(val)
                
                if p_name:
                    lab_inputs[p_name] = (
                        p_name,
                        p_unit,
                        *values[:5]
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

    with st.expander("📋 Quick-Paste Culture & Sensitivity (C&S) Parser (from LIS / EHR / Live Text)", expanded=False):
        st.caption("Paste a microbiology C&S report below. It extracts the specimen, collection date, organism (or No Growth), and groups antibiotics into **S / I / R** (handles MIC numbers too).")
        qpcs_c1, qpcs_c2 = st.columns([3, 1])
        with qpcs_c1:
            txt_qp_cs = st.text_area(
                "Paste C&S / sensitivity report here",
                key="txt_qp_cs",
                height=130,
                placeholder="e.g.\nSpecimen: Blood C&S\nCollection Date: 28/12/2026\nOrganism: Klebsiella pneumoniae (ESBL)\nAmpicillin    R\nAmoxicillin/Clavulanate    R\nCeftriaxone    >=64    R\nPiperacillin/Tazobactam    S\nMeropenem    <=0.25    S\nGentamicin    I"
            )
        with qpcs_c2:
            _cs_row_opts = ["Auto-match by Specimen"] + [f"Row #{_ri}" for _ri in range(1, 11)]
            sel_qp_cs_row = st.selectbox("Target C&S Row", _cs_row_opts, key="sel_qp_cs_row")
            if st.button("⚡ Parse C&S", key="btn_parse_qp_cs"):
                _cs_raw = str(st.session_state.get("txt_qp_cs", "") or "")
                _cs_lines = [ln.strip() for ln in _cs_raw.splitlines() if ln.strip()]

                # 1. Specimen detection (supports hospital typo TRACHAEL as well as TRACHEAL)
                _spec_found = ""
                _m_spec = re.search(r"(?:Sample\s*Type|Specimen|Sample|Source|Site)\s*[:\-]\s*([^\n]+)", _cs_raw, flags=re.IGNORECASE)
                _spec_hint = _m_spec.group(1).strip() if _m_spec else _cs_raw[:250]
                _spec_low = _spec_hint.lower()
                _row_auto = 10
                if "peri-cvl" in _spec_low or "peri cvl" in _spec_low or "tip" in _spec_low:
                    _spec_found, _row_auto = "Peri-CVL C&S", 7
                elif "cvl lumen" in _spec_low or "lumen" in _spec_low:
                    _spec_found, _row_auto = "CVL Lumen C&S", 8
                elif "blood" in _spec_low or "b c&s" in _spec_low or "bc&s" in _spec_low:
                    _spec_found = "Blood C&S"
                    _row_auto = 1 if not st.session_state.get("txt_cs_org_1", "") else 2
                elif "tracheal" in _spec_low or "trachael" in _spec_low or re.search(r"\b(?:ta|eta)\b", _spec_low):
                    _spec_found, _row_auto = "Tracheal Aspirate (TA) C&S", 4
                elif "bal" in _spec_low or "bronchoalveolar" in _spec_low:
                    _spec_found, _row_auto = "BAL C&S", 5
                elif "sputum" in _spec_low:
                    _spec_found, _row_auto = "Sputum C&S", 3
                elif "urine" in _spec_low or "ufeme" in _spec_low or "msu" in _spec_low:
                    _spec_found, _row_auto = "Urine C&S", 6
                elif any(_wk in _spec_low for _wk in ["wound", "swab", "pus", "tissue"]):
                    _spec_found, _row_auto = "Wound Swab C&S", 9
                elif _m_spec:
                    _spec_found, _row_auto = _m_spec.group(1).strip(), 10

                if sel_qp_cs_row == "Auto-match by Specimen":
                    _target_cs_row = _row_auto
                else:
                    _target_cs_row = int(sel_qp_cs_row.split("#")[1])

                # 2. Collection Date (handles Sample Date Time :)
                _cs_date = ""
                _m_dt_lbl = re.search(r"(?:Sample\s*Date\s*Time|Collect(?:ion|ed)?\s*Date|Sample\s*Date|Date)\s*[:\-]?\s*(\d{1,2}[/\-]\d{1,2}(?:[/\-]\d{2,4})?)", _cs_raw, flags=re.IGNORECASE)
                if _m_dt_lbl:
                    _cs_date = _m_dt_lbl.group(1)
                else:
                    _m_dt_any = re.search(r"\b(\d{1,2}[/\-]\d{1,2}(?:[/\-]\d{2,4})?)\b", _cs_raw)
                    if _m_dt_any:
                        _cs_date = _m_dt_any.group(1)

                # 3. Organism / Finding (handles labeled "Organism:" AND numbered "1. Methicillin Resistant ...")
                _cs_org = ""
                _m_org = re.search(r"(?:Organism|Isolate(?:d)?|Growth|Culture\s*Result)\s*[:\-]\s*([^\n]+)", _cs_raw, flags=re.IGNORECASE)
                if _m_org:
                    _cs_org = _m_org.group(1).strip()
                else:
                    _m_org_num = re.search(r"^\s*\d+\.\s+([A-Za-z][^\n=]{3,90})", _cs_raw, flags=re.MULTILINE)
                    if _m_org_num:
                        _cs_org = _m_org_num.group(1).strip()
                    elif re.search(r"\b(?:no\s+growth|no\s+significant\s+growth|no\s+organism\s+isolated|ng)\b", _cs_raw, flags=re.IGNORECASE):
                        _cs_org = "No Growth (NG)"
                    elif re.search(r"\bmixed\s+growth\b", _cs_raw, flags=re.IGNORECASE):
                        _cs_org = "Mixed growth"
                    elif re.search(r"\bcontaminat", _cs_raw, flags=re.IGNORECASE):
                        _cs_org = "Possible contaminant"

                # 4. Antibiotic Sensitivity Parsing (S / I / R / SDD)
                _s_list, _i_list, _r_list = [], [], []
                _skip_prefixes = (
                    "specimen", "sample", "source", "site", "collection", "collected", "date",
                    "time", "patient", "name", "ic", "rn", "ward", "hospital", "organism",
                    "isolate", "growth", "result", "culture", "comment", "note", "remarks",
                    "reported", "verified", "antibiotic", "drug", "interpretation", "mic",
                    "test", "unit", "ref.", "ref range", "report status", "sensitivity (",
                    "s=sensitive", "sdd=", "measures", "contact precautions", "*"
                )

                def _add_uniq(_lst, _item):
                    _clean = re.sub(r"\s+", " ", _item.strip(" ,;:-")).strip()
                    if len(_clean) >= 2 and _clean.lower() not in [x.lower() for x in _lst]:
                        _lst.append(_clean)

                # Filter out legend / footer / separator lines
                _clean_cs_lines = []
                for _ln in _cs_lines:
                    _low_ln = _ln.lower()
                    if set(_ln.strip()) <= {"=", "-", "_", " "}:
                        continue
                    if _low_ln.startswith("comment"):
                        break
                    if _low_ln.startswith(("s=sensitive", "sdd=", "pos=positive")):
                        continue
                    _clean_cs_lines.append(_ln)

                # 4a. Grouped lines like "Sensitive: Ceftriaxone, Gentamicin"
                for _ln in _clean_cs_lines:
                    _mg_s = re.match(r"^(?:Sensitive|Susceptible|S)\s*[:\-]\s*(.+)$", _ln, flags=re.IGNORECASE)
                    _mg_r = re.match(r"^(?:Resistant|R)\s*[:\-]\s*(.+)$", _ln, flags=re.IGNORECASE)
                    _mg_i = re.match(r"^(?:Intermediate|SDD|I)\s*[:\-]\s*(.+)$", _ln, flags=re.IGNORECASE)
                    if _mg_s:
                        for _ab in re.split(r"[,;]+", _mg_s.group(1)):
                            _add_uniq(_s_list, _ab)
                    elif _mg_r:
                        for _ab in re.split(r"[,;]+", _mg_r.group(1)):
                            _add_uniq(_r_list, _ab)
                    elif _mg_i:
                        for _ab in re.split(r"[,;]+", _mg_i.group(1)):
                            _add_uniq(_i_list, _ab)

                # 4b. Table / line-by-line rows like "Cloxacillin (Staph aureus)   R" or "Meropenem   <=0.25   S"
                _row_pat = re.compile(
                    r"^([A-Za-z][A-Za-z0-9/\-\+\(\)\s]{1,50}?)"
                    r"(?:\s*[:\-\t]\s*|\s+)"
                    r"(?:[<>]=?\s*\d+(?:\.\d+)?(?:\s*(?:mg/L|ug/mL|mcg/mL))?(?:\s*[:\-\t]\s*|\s+))?"
                    r"(Sensitive|Susceptible|Resistant|Intermediate|SDD|S|I|R)\s*$",
                    flags=re.IGNORECASE
                )
                for _ln in _clean_cs_lines:
                    _low_ln = _ln.lower()
                    if any(_low_ln.startswith(_sp) for _sp in _skip_prefixes) or re.match(r"^\d+\.", _ln):
                        continue
                    _mr = _row_pat.match(_ln)
                    if _mr:
                        _ab_name = _mr.group(1).strip(" ,;:-")
                        _ab_name = re.sub(r"\s+[<>]=?\s*\d+(?:\.\d+)?$", "", _ab_name).strip()
                        _ab_code = _mr.group(2).upper()
                        if _ab_name.lower() in _skip_prefixes:
                            continue
                        if _ab_code in ("S", "SENSITIVE", "SUSCEPTIBLE"):
                            _add_uniq(_s_list, _ab_name)
                        elif _ab_code in ("R", "RESISTANT"):
                            _add_uniq(_r_list, _ab_name)
                        elif _ab_code in ("I", "INTERMEDIATE", "SDD"):
                            _add_uniq(_i_list, _ab_name)

                # 4c. Fallback for iPhone Live Text / Google Lens column-block paste:
                #     antibiotic names stacked, then a block of standalone S / I / R / SDD lines
                if not (_s_list or _i_list or _r_list):
                    _ab_names_blk = []
                    _sir_codes_blk = []
                    _seen_code = False
                    for _ln in _clean_cs_lines:
                        _low_ln = _ln.lower()
                        _tok = _ln.strip().upper()
                        if _tok in ("S", "I", "R", "SDD", "SENSITIVE", "SUSCEPTIBLE", "INTERMEDIATE", "RESISTANT"):
                            _seen_code = True
                            _sir_codes_blk.append(_tok)
                        elif not _seen_code:
                            if (any(_low_ln.startswith(_sp) for _sp in _skip_prefixes)
                                    or re.match(r"^\d+\.", _ln)
                                    or _tok in ("RESULT", "UNIT", "REF. RANGE", "CULTURE AND SENSITIVITY")):
                                continue
                            if re.match(r"^[A-Za-z][A-Za-z0-9/\-\+\(\)\s]{2,50}$", _ln):
                                _ab_names_blk.append(_ln.strip())
                    if _ab_names_blk and len(_ab_names_blk) == len(_sir_codes_blk):
                        for _ab_name, _ab_code in zip(_ab_names_blk, _sir_codes_blk):
                            if _ab_code in ("S", "SENSITIVE", "SUSCEPTIBLE"):
                                _add_uniq(_s_list, _ab_name)
                            elif _ab_code in ("R", "RESISTANT"):
                                _add_uniq(_r_list, _ab_name)
                            elif _ab_code in ("I", "INTERMEDIATE", "SDD"):
                                _add_uniq(_i_list, _ab_name)

                _abx_parts = []
                if _s_list:
                    _abx_parts.append("S: " + ", ".join(_s_list))
                if _i_list:
                    _abx_parts.append("I: " + ", ".join(_i_list))
                if _r_list:
                    _abx_parts.append("R: " + ", ".join(_r_list))
                _cs_abx_str = " | ".join(_abx_parts)

                _any_cs = False
                if _spec_found and sel_qp_cs_row != "Auto-match by Specimen":
                    st.session_state[f"txt_cs_spec_{_target_cs_row}"] = _spec_found
                    _any_cs = True
                elif _spec_found and not st.session_state.get(f"txt_cs_spec_{_target_cs_row}", ""):
                    st.session_state[f"txt_cs_spec_{_target_cs_row}"] = _spec_found
                    _any_cs = True
                if _cs_date:
                    st.session_state[f"txt_cs_date_{_target_cs_row}"] = _cs_date
                    _any_cs = True
                if _cs_org:
                    st.session_state[f"txt_cs_org_{_target_cs_row}"] = _cs_org
                    _any_cs = True
                if _cs_abx_str:
                    st.session_state[f"txt_cs_abx_{_target_cs_row}"] = _cs_abx_str
                    _any_cs = True

                if _any_cs:
                    st.session_state["draft_restore_version"] = int(st.session_state.get("draft_restore_version", 0) or 0) + 1
                    st.success(f"Filled C&S Row #{_target_cs_row}!")
                    st.rerun()
                else:
                    st.warning("No C&S fields found. Include lines like Organism: ..., Ceftriaxone S, Ampicillin R, or Sensitive: ...")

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
            _auto_age = int(st.session_state.get("calc_pt_age", 0) or 0)
            if _auto_age < 18:
                _m_ra = re.search(r"(\d{1,3})", str(st.session_state.get("age_sex", "") or ""))
                _auto_age = int(_m_ra.group(1)) if _m_ra and 18 <= int(_m_ra.group(1)) <= 120 else 65
            calc_age_in = st.number_input("Age (years)", min_value=18, max_value=120, value=max(18, min(120, _auto_age)), key="num_abx_calc_age")
        with c_calc2:
            _auto_gen_s = str(st.session_state.get("_ic_auto_gender", "") or st.session_state.get("age_sex", "")).lower()
            _is_auto_f = ("female" in _auto_gen_s) or (_auto_gen_s == "f") or bool(re.search(r"\bf\b", _auto_gen_s))
            calc_gender_in = st.selectbox("Gender", ["Male", "Female"], index=1 if _is_auto_f else 0, key="sel_abx_calc_gender")
        with c_calc3:
            calc_wt_in = st.number_input("Weight (kg)", min_value=20.0, max_value=250.0, value=float(st.session_state.get("num_pt_weight_kg", 60.0)), step=0.5, key="num_abx_calc_wt")
        with c_calc4:
            live_scr = 0.0
            for k in ['sel_creat_d10', 'sel_creat_d9', 'sel_creat_d8', 'sel_creat_d7', 'sel_creat_d6', 'sel_creat_d5', 'sel_creat_d4', 'sel_creat_d3', 'sel_creat_d2', 'sel_creat_d1', 'txt_scr', 'txt_creat']:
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
            sel_pt_color = st.selectbox("Periphery / Color", ["Nil / Not Applicable", "Pink", "Pale", "Flushed", "Jaundiced", "Cyanosed"], key="sel_pt_color")
            mult_resp_pattern = st.multiselect("Respiratory Pattern (Select all that apply)", ["Normal / Unlabored", "Labored", "Tachypnoeic", "Kussmaul", "Cheyne-Stokes", "Mouth breathing", "Purse lip", "Abdominal breathing", "Shallow"], default=[], key="mult_resp_pattern")
            sel_pulse_vol = st.selectbox("Pulse Volume", ["Nil / Not Applicable", "Normal", "Bounding", "Fair", "Feeble", "Not detected"], key="sel_pulse_vol")
            sel_pulse_rhythm = st.selectbox("Pulse Rhythm", ["Nil / Not Applicable", "Regular", "Regularly Irregular", "Irregularly Irregular"], key="sel_pulse_rhythm")

        with col_v2:
            sel_gcs_loc = st.selectbox("Level of Consciousness", ["Nil / Not Applicable", "Active / Alert", "Intubated", "Lethargy", "Stupor", "Agitated", "Drowsy", "Unresponsive"], key="sel_gcs_loc")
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

        # Live On-Admission Hemodynamic Indices Table
        _h_map = round((num_sbp_mmHg + 2 * num_dbp_mmHg) / 3.0, 1) if (num_sbp_mmHg > 0 and num_dbp_mmHg > 0) else None
        _h_si = round(num_hr_bpm / num_sbp_mmHg, 2) if (num_hr_bpm > 0 and num_sbp_mmHg > 0) else None
        _h_dsi = round(num_hr_bpm / num_dbp_mmHg, 2) if (num_hr_bpm > 0 and num_dbp_mmHg > 0) else None
        _h_pfr = round(num_pao2_mmHg / (num_fio2_pct / 100.0), 0) if (num_pao2_mmHg > 0 and num_fio2_pct > 0) else None
        _h_aa = round(((num_fio2_pct / 100.0) * 713.0) - (num_paco2_mmHg / 0.8) - num_pao2_mmHg, 0) if (num_fio2_pct > 0 and num_pao2_mmHg > 0 and num_paco2_mmHg > 0) else None
        if any(x is not None for x in (_h_map, _h_si, _h_dsi, _h_pfr, _h_aa)) and pd is not None:
            st.markdown("**On-Admission Hemodynamic & Oxygenation Table**")
            _hemo_tbl = pd.DataFrame([{
                "MAP (mmHg)": f"{_h_map}" if _h_map is not None else "—",
                "DBP (mmHg)": f"{num_dbp_mmHg}" if num_dbp_mmHg > 0 else "—",
                "Shock Index (SI)": f"{_h_si}" if _h_si is not None else "—",
                "DSI (HR/DBP)": f"{_h_dsi}" if _h_dsi is not None else "—",
                "P/F Ratio (PFR)": f"{int(_h_pfr)}" if _h_pfr is not None else "—",
                "A-a Gradient": f"{int(_h_aa)}" if _h_aa is not None else "—",
            }])
            st.table(_hemo_tbl)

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
        calc_rox_index = round((num_spo2_pct / (num_fio2_pct / 100.0)) / num_rr_min, 2) if (num_spo2_pct > 0 and num_fio2_pct > 0 and num_rr_min > 0) else 0.0
        calc_rox_hr_index = round((calc_rox_index / num_hr_bpm) * 100.0, 2) if (calc_rox_index > 0 and num_hr_bpm > 0) else 0.0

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
            st.metric("ROX Index (SpO2/FiO2/RR)", f"{calc_rox_index}", delta="Low Risk (≥ 4.88)" if calc_rox_index >= 4.88 else ("Indeterminate (3.85–4.87)" if calc_rox_index >= 3.85 else "High HFNC Failure (< 3.85)"))
            st.metric("ROX-HR Index (ROX/HR × 100)", f"{calc_rox_hr_index}", delta="Lower Risk (≥ 6.80)" if calc_rox_hr_index >= 6.80 else "Monitor / Higher Risk (< 6.80)")
        with c_m3:
            st.metric("A-a Gradient", f"{calc_aa_gradient} mmHg")
            _prev_rox_def = 0.0
            _frv_snap = st.session_state.get("first_ward_review", {})
            if isinstance(_frv_snap, dict) and _frv_snap.get("rox_index"):
                try:
                    _prev_rox_def = float(_frv_snap.get("rox_index") or 0.0)
                except (TypeError, ValueError):
                    _prev_rox_def = 0.0
            num_rox_baseline = float(st.number_input("Baseline ROX (auto-pulls 1st RV if saved)", min_value=0.0, max_value=50.0, value=_prev_rox_def, step=0.01, format="%.2f", key="num_rox_baseline"))
            calc_delta_rox = round(calc_rox_index - num_rox_baseline, 2) if (calc_rox_index > 0 and num_rox_baseline > 0) else 0.0
            if calc_rox_index > 0 and num_rox_baseline > 0:
                _d_pct = round((calc_delta_rox / num_rox_baseline) * 100.0, 1)
                st.metric("Δ ROX (Current − Baseline)", f"{calc_delta_rox:+.2f}", delta=f"{_d_pct:+.1f}% ({'Improving' if calc_delta_rox >= 0 else 'Worsening'})")
            else:
                st.metric("Δ ROX (Current − Baseline)", "—", delta="Enter baseline ROX")
            st.caption("💡 *Patient CrCl & eGFR are calculated in the Antibiotic Renal Dosing section (Tab 5).*" )

        st.markdown("---")

        # 🫀 ECG Block
        st.subheader("🫀 ECG & Cardiac Rhythm")
        txt_ecg = st.text_area("ECG Findings", value="", key="txt_ecg", placeholder="e.g. Sinus rhythm, Q waves in V1-V3, T wave inversions")

        st.markdown("---")
        # ==========================================
        # SAVE FIRST WARD REVIEW SNAPSHOT
        # ==========================================
        st.caption("🧮 **APACHE II**, NIHSS, CHA₂DS₂-VASc, HAS-BLED, ASCVD, PERC & PESI/sPESI are on the **Clinical Scores** page in the sidebar.")
        st.markdown("---")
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
                    "rox_hr_index": calc_rox_hr_index,
                    "delta_rox": calc_delta_rox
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
                    "rox_index": calc_rox_index,
                    "rox_hr_index": calc_rox_hr_index,
                    "delta_rox": calc_delta_rox
                }
                st.session_state["followup_review_snapshots"][
                    selected_fu_idx
                ] = fu_snapshot
                st.success(
                    f"Follow-Up Review #{selected_fu_idx} saved successfully."
                )

    with tab_w2:
        st.subheader("🩺 Section 5: POCUS Assessments & Haemodynamic Monitoring")

        # Interactive Clickable LUS — only shown if Lung POCUS is checked Yes
        st.markdown("#### 1. Lung POCUS (LUS)")
        chk_lung_pocus_done = st.checkbox(
            "Lung POCUS Done? (Yes — Show Lung Visual Map)",
            value=bool(st.session_state.get("chk_lung_pocus_done", False)),
            key="chk_lung_pocus_done"
        )
        if chk_lung_pocus_done:
            st.session_state["sel_pocus_lung_status"] = "Done"
            _lus_pad1, _lus_mid, _lus_pad2 = st.columns([0.15, 0.70, 0.15])
            with _lus_mid:
                st.markdown(
                    "<style>"
                    "div[data-testid='stVerticalBlock'] iframe[title*='image_coordinates'] {max-width: 300px !important; margin: 0 auto !important; display: block !important;}"
                    "</style>",
                    unsafe_allow_html=True
                )
                try:
                    from pocus_visual import render_lus
                    render_lus()
                except Exception as _lus_err:
                    st.warning(
                        "Clickable Lung POCUS module (`pocus_visual.py`) could not be loaded. "
                        "Keep `pocus_visual.py`, `lus_front.png`, and `lus_posterior.png` in the same folder as this app, "
                        "and install `streamlit-image-coordinates` and `Pillow` (`pip install -r requirements_pocus.txt`)."
                    )
                    st.caption(f"Details: {_lus_err}")
        else:
            st.session_state["sel_pocus_lung_status"] = "Not Done"
            st.caption("Lung POCUS: Not done (tick **Yes** above to open the lung map).")

        st.divider()

        # Interactive Clickable Visual VExUS — only shown if IVC > 2 cm
        st.markdown("#### 2. IVC & VExUS Assessment")
        chk_ivc_gt2 = st.checkbox(
            "IVC > 2.0 cm? (Yes — Show VExUS Images)",
            value=bool(st.session_state.get("chk_ivc_gt2", False)),
            key="chk_ivc_gt2"
        )
        if chk_ivc_gt2:
            try:
                from vexus_visual import render_visual_vexus
                render_visual_vexus()
            except Exception as _vex_err:
                st.warning(
                    "Visual VExUS module (`vexus_visual.py`) could not be loaded. "
                    "Keep `vexus_visual.py` and all 9 `vexus_*.png` images in the same folder as this app, "
                    "and install `streamlit-image-coordinates` and `Pillow` (`pip install -r requirements_vexus.txt`)."
                )
                st.caption(f"Details: {_vex_err}")
        else:
            st.session_state["sel_vexus_grade"] = "Not Done"
            st.caption("VExUS: Not done (tick **IVC > 2.0 cm** above if dilated to open VExUS grading).")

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

        st.markdown("#### 5. Other Scans")
        chk_pocus_usg_kub = st.checkbox("USG KUB", value=bool(st.session_state.get("chk_pocus_usg_kub", False)), key="chk_pocus_usg_kub")
        if chk_pocus_usg_kub:
            txt_pocus_usg_kub = st.text_input("USG KUB Findings", value=st.session_state.get("txt_pocus_usg_kub", ""), key="txt_pocus_usg_kub", placeholder="e.g. Bilateral hydronephrosis / normal kidneys / cortical thinning / bladder distension")

        chk_pocus_usg_abd = st.checkbox("USG Abdomen", value=bool(st.session_state.get("chk_pocus_usg_abd", False)), key="chk_pocus_usg_abd")
        if chk_pocus_usg_abd:
            txt_pocus_usg_abd = st.text_input("USG Abdomen Findings", value=st.session_state.get("txt_pocus_usg_abd", ""), key="txt_pocus_usg_abd", placeholder="e.g. Ascites / hepatosplenomegaly / gallstones / free fluid")

        chk_pocus_usg_soft = st.checkbox("USG Musculoskeletal / Thyroid / Breast / LN / etc.", value=bool(st.session_state.get("chk_pocus_usg_soft", False)), key="chk_pocus_usg_soft")
        if chk_pocus_usg_soft:
            txt_pocus_usg_soft = st.text_input("USG Musculoskeletal / Thyroid / Breast / LN Findings", value=st.session_state.get("txt_pocus_usg_soft", ""), key="txt_pocus_usg_soft", placeholder="e.g. Soft tissue collection / abscess / thyroid nodule / enlarged lymph node")

        st.markdown("#### 6. Repeated / Serial POCUS Across Reviews")
        _sp_b1, _sp_b2 = st.columns([1.2, 1.8])
        with _sp_b1:
            _sp_save_lbl = st.selectbox(
                "Save Current Scan As",
                ["First RV", "Repeat #1", "Repeat #2", "Repeat #3", "Repeat #4"],
                key="sel_sp_save_lbl",
                label_visibility="collapsed"
            )
        with _sp_b2:
            if st.button("📋 Copy Current Scan Above → Table", key="btn_copy_pocus_to_serial"):
                _cur_ps = _get_completed_pocus_summary(st.session_state)
                if isinstance(_cur_ps, list):
                    _cur_ps_txt = "; ".join(str(_x).strip() for _x in _cur_ps if str(_x).strip())
                else:
                    _cur_ps_txt = str(_cur_ps or "").strip()
                if _cur_ps_txt:
                    _rows_cur = list(st.session_state.get("serial_pocus_rows", st.session_state.get("_serial_pocus_seed", [])) or [])
                    _oi_cur = str(st.session_state.get("txt_overall_interpretation", "") or "").strip()
                    _replaced = False
                    for _rc in _rows_cur:
                        if isinstance(_rc, dict) and str(_rc.get("Review / Date", "") or "").strip().lower() == _sp_save_lbl.lower():
                            _rc["POCUS Summary"] = _cur_ps_txt
                            if _oi_cur:
                                _rc["Impression"] = _oi_cur
                            _replaced = True
                            break
                    if not _replaced:
                        _rows_cur.append({"Review / Date": _sp_save_lbl, "POCUS Summary": _cur_ps_txt, "Impression": _oi_cur})
                    st.session_state["_serial_pocus_seed"] = _rows_cur
                    st.session_state["serial_pocus_rows"] = _rows_cur
                    st.session_state["draft_restore_version"] = int(st.session_state.get("draft_restore_version", 0) or 0) + 1
                    st.rerun()
                else:
                    st.warning("Fill in any POCUS finding above (Lung, VExUS, DVT, Cardiac, or Other Scans) first.")
        if pd is not None:
            if "_serial_pocus_seed" not in st.session_state:
                st.session_state["_serial_pocus_seed"] = [
                    {"Review / Date": "First RV", "POCUS Summary": "", "Impression": ""},
                    {"Review / Date": "Repeat #1", "POCUS Summary": "", "Impression": ""},
                ]
            _spocus_df = pd.DataFrame(st.session_state["_serial_pocus_seed"])
            _spocus_edit = st.data_editor(
                _spocus_df,
                num_rows="dynamic",
                hide_index=True,
                **_w_kw(True),
                key=f"ed_serial_pocus_{st.session_state.get('draft_restore_version', 0)}"
            )
            st.session_state["serial_pocus_rows"] = _spocus_edit.to_dict(orient="records")

        st.markdown("### 🧠 Overall Interpretation")
        txt_overall_interpretation = st.text_area("Overall Interpretation", value=st.session_state.get("txt_overall_interpretation", ""), key="txt_overall_interpretation", placeholder="e.g. Acute Decompensated Heart Failure secondary to NSTEMI with AKI Stage 2")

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
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;background:#fef3c7;font-weight:700;color:#92400e;">DS: 8 mg in 50 mL D5/NSD5<br>(160 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">SS: 4 mg/50 mL (80 mcg/mL)<br>QS: 16 mg/50 mL (320 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;"><b>0.05 → 2.0 mcg/kg/min</b><br><span style="color:#16a34a;">Low: 0.05–0.1</span> | <span style="color:#ca8a04;">Mod: 0.1–0.25</span> | <span style="color:#dc2626;">High: &gt;0.25</span></td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">🚨 Alert &gt;0.25 mcg/kg/min; CVL preferred; avoid NaHCO3</td>
                        </tr>
                        <tr>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;font-weight:700;">Adrenaline</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;background:#fef3c7;font-weight:700;color:#92400e;">6 mg in 50 mL NS/D5<br>(120 mcg/mL)</td>
                          <td style="padding:6px 8px;border:1px solid #cbd5e1;">SS: 3 mg/50 mL (60 mcg/mL)</td>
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
                    sel_ino_conc = st.selectbox("Preparation / Concentration", ["Standard DS (8 mg in 50 mL = 160 mcg/mL)", "Single Strength (4 mg in 50 mL = 80 mcg/mL)", "Quad Strength (16 mg in 50 mL = 320 mcg/mL)"], key="sel_ino_conc_norad")
                    conc_mcg_ml = 160.0 if "8 mg" in sel_ino_conc else (80.0 if "4 mg" in sel_ino_conc else 320.0)
                    unit_str = "mcg/kg/min"
                elif sel_vp_agent == "Adrenaline":
                    sel_ino_conc = st.selectbox("Preparation / Concentration", ["Standard (6 mg in 50 mL = 120 mcg/mL)", "Single Strength (3 mg in 50 mL = 60 mcg/mL)"], key="sel_ino_conc_adren")
                    conc_mcg_ml = 120.0 if "6 mg" in sel_ino_conc else 60.0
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

            # ---- Multi-Day Persistent Inotropes Trend Log ----
            if "ino_trend_history" not in st.session_state or not isinstance(st.session_state["ino_trend_history"], list):
                st.session_state["ino_trend_history"] = []
            st.markdown("#### 📈 Multi-Day Inotropes Trend Log (Never Overwritten)")
            _ilc1, _ilc2, _ilc3 = st.columns([2, 1, 1])
            with _ilc1:
                _ino_log_lbl = st.text_input(
                    "Date / Day Label (e.g. D1 01/01, D2 AM)",
                    value="",
                    key="txt_ino_log_label",
                    placeholder="Auto-labels with today's date/time if blank",
                )
            with _ilc2:
                if st.button("➕ Log Inotrope Reading", key="btn_log_ino_trend", use_container_width=True):
                    _lbl = (_ino_log_lbl or "").strip() or datetime.now().strftime("%d/%m %H:%M")
                    _ag_str = ", ".join([x for x in (st.session_state.get("mult_inotropes_ward", []) or []) if x and x != "Nil / None"])
                    _dose_use = (txt_plan_ino_final_dose or "").strip() or (txt_plan_ino_init_dose or "").strip()
                    _sbp_use = num_ino_post_sbp if num_ino_post_sbp > 0 else num_ino_pre_sbp
                    _dbp_use = num_ino_post_dbp if num_ino_post_dbp > 0 else num_ino_pre_dbp
                    _hr_use = num_ino_post_hr if num_ino_post_hr > 0 else num_ino_pre_hr
                    _map_use = round(_dbp_use + (_sbp_use - _dbp_use) / 3.0, 1) if (_sbp_use > 0 and _dbp_use > 0) else 0.0
                    _si_use = round(_hr_use / _sbp_use, 2) if (_hr_use > 0 and _sbp_use > 0) else 0.0
                    _dsi_use = round(_hr_use / _dbp_use, 2) if (_hr_use > 0 and _dbp_use > 0) else 0.0
                    # Extract max numeric mcg/kg/min or mL/hr for peak ranking
                    _dose_nums = [float(m) for m in re.findall(r"(\d+(?:\.\d+)?)", _dose_use)] if _dose_use else []
                    _dose_score = max(_dose_nums) if _dose_nums else 0.0
                    st.session_state["ino_trend_history"].append({
                        "label": _lbl,
                        "agents": _ag_str or "-",
                        "dose": _dose_use or "-",
                        "dose_score": _dose_score,
                        "bp": f"{_sbp_use}/{_dbp_use}" if (_sbp_use > 0 and _dbp_use > 0) else "-",
                        "map": _map_use,
                        "dbp": _dbp_use,
                        "hr": _hr_use,
                        "si": _si_use,
                        "dsi": _dsi_use,
                        "action": sel_plan_ino_action or "-",
                    })
                    st.success(f"Logged **{_lbl}** to Inotropes Trend.")
            with _ilc3:
                if st.session_state["ino_trend_history"]:
                    if st.button("↩️ Undo Last", key="btn_undo_ino_trend", use_container_width=True):
                        st.session_state["ino_trend_history"].pop()
                        st.rerun()

            if st.session_state["ino_trend_history"] and pd is not None:
                _ino_cols = {
                    "Parameter": ["Agent(s)", "Dose & Rate", "BP (mmHg)", "MAP (mmHg)", "HR (bpm)", "Shock Index", "DSI (HR/DBP)", "Action"]
                }
                for _idx, _ent in enumerate(st.session_state["ino_trend_history"], 1):
                    _cname = _ent.get("label") or f"Entry {_idx}"
                    # Keep column names unique if same label logged twice
                    if _cname in _ino_cols:
                        _cname = f"{_cname} (#{_idx})"
                    _ino_cols[_cname] = [
                        _ent.get("agents", "-"),
                        _ent.get("dose", "-"),
                        _ent.get("bp", "-"),
                        f"{_ent['map']:.1f}" if _ent.get("map", 0) > 0 else "-",
                        str(_ent["hr"]) if _ent.get("hr", 0) > 0 else "-",
                        f"{_ent['si']:.2f}" if _ent.get("si", 0) > 0 else "-",
                        f"{_ent['dsi']:.2f}" if _ent.get("dsi", 0) > 0 else "-",
                        _ent.get("action", "-"),
                    ]
                st.dataframe(pd.DataFrame(_ino_cols), hide_index=True, use_container_width=True)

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

                if "o2_trend_history" not in st.session_state or not isinstance(st.session_state["o2_trend_history"], list):
                    st.session_state["o2_trend_history"] = []

                _o2lc1, _o2lc2, _o2lc3 = st.columns([2, 1, 1])
                with _o2lc1:
                    _o2_log_lbl = st.text_input(
                        "Date / Day Label (e.g. D1 01/01, D2 AM)",
                        value="",
                        key="txt_o2_log_label",
                        placeholder="Auto-labels with today's date/time if blank",
                    )
                with _o2lc2:
                    if st.button("➕ Log O₂ Reading", key="btn_log_o2_trend", use_container_width=True):
                        _olbl = (_o2_log_lbl or "").strip() or datetime.now().strftime("%d/%m %H:%M")
                        st.session_state["o2_trend_history"].append({
                            "label": _olbl,
                            "modality": curr_m if curr_m != "Not recorded" else "-",
                            "fio2": float(curr_f or 0),
                            "pao2": float(curr_p or 0.0),
                            "paco2": float(curr_c or 0.0),
                            "pf": float(curr.get("pf") or 0.0),
                            "pao_alv": float(curr.get("pao_alv") or 0.0),
                            "aa": float(curr.get("aa") or 0.0),
                            "action": f"{o2_act} ({o2_aim})" if (o2_aim != "-" and o2_aim.strip()) else f"{o2_act}",
                        })
                        st.success(f"Logged **{_olbl}** to Oxygenation Trend.")
                with _o2lc3:
                    if st.session_state["o2_trend_history"]:
                        if st.button("↩️ Undo Last", key="btn_undo_o2_trend", use_container_width=True):
                            st.session_state["o2_trend_history"].pop()
                            st.rerun()

                # Append all saved historical columns BEFORE Previous / Current
                _merged_o2 = {"Parameter": trend_data["Parameter"]}
                for _oidx, _oent in enumerate(st.session_state["o2_trend_history"], 1):
                    _ocname = _oent.get("label") or f"Day {_oidx}"
                    if _ocname in _merged_o2:
                        _ocname = f"{_ocname} (#{_oidx})"
                    _merged_o2[_ocname] = [
                        _oent.get("modality", "-"),
                        f"{_oent['fio2']:g}%" if _oent.get("fio2", 0) > 0 else "-",
                        f"{_oent['pao2']:.1f}" if _oent.get("pao2", 0) > 0 else "-",
                        f"{_oent['paco2']:.1f}" if _oent.get("paco2", 0) > 0 else "-",
                        format_resp_value(_oent.get("pf")),
                        format_resp_value(_oent.get("pao_alv")),
                        format_resp_value(_oent.get("aa")),
                        _oent.get("action", "-"),
                    ]
                _merged_o2["Previous"] = trend_data["Previous"]
                _merged_o2["Current / Planned"] = trend_data["Current / Planned"]

                st.dataframe(
                    _merged_o2,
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
                sel_plan_comb_freq = st.selectbox("Combivent Frequency", ["4 hrly", "PRN", "QID"], key="sel_plan_comb_freq")
            chk_plan_salb_neb = st.checkbox("Neb Salbutamol 2.5mg", key="chk_plan_salb_neb")
            if chk_plan_salb_neb:
                sel_plan_salb_freq = st.selectbox("Salbutamol Frequency", ["Hourly", "2 hrly", "4 hrly"], key="sel_plan_salb_freq")
            chk_plan_pulm_neb = st.checkbox("Neb Pulmicort (Budesonide)", key="chk_plan_pulm_neb")
            if chk_plan_pulm_neb:
                sel_plan_pulm_dose = st.selectbox("Pulmicort Dose & Frequency", ["0.5mg BD", "1mg BD", "0.5mg OD"], key="sel_plan_pulm_dose")
        with c_neb2:
            chk_plan_gtn_neb = st.checkbox("Neb GTN 5mg", key="chk_plan_gtn_neb")
            if chk_plan_gtn_neb:
                sel_plan_gtn_freq = st.selectbox("GTN Frequency", ["QID", "4 hrly", "PRN"], key="sel_plan_gtn_freq")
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
            chk_proc_others = st.checkbox("Others (specify procedure)", value=bool(st.session_state.get("chk_proc_others", False)), key="chk_proc_others")
            if chk_proc_others:
                txt_proc_others = st.text_input("Other Procedure Details (Name, Site, Date, Findings)", value=st.session_state.get("txt_proc_others", ""), key="txt_proc_others", placeholder="e.g. Joint aspiration right knee, bone biopsy, pigtail catheter...")

        st.markdown("---")
        st.markdown("#### Active Drainage / Aspirate Chart")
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
            mult_rrt_indications = st.multiselect("Select RRT Indications:", ["For Ultrafiltration (UF)", "Acute Kidney Injury (AKI)", "End-Stage Renal Failure (ESRF)", "Refractory Hyperkalemia", "Severe Metabolic Acidosis", "Uremic Encephalopathy / Pericarditis", "Drug Overdose / Toxicity", "Special Circumstances", "Others"], default=[], key="mult_rrt_indications")
            if "Others" in mult_rrt_indications:
                txt_rrt_ind_others = st.text_input("Specify Other RRT Indication / Reason", value=st.session_state.get("txt_rrt_ind_others", ""), key="txt_rrt_ind_others", placeholder="e.g. Severe hyperammonaemia / rhabdomyolysis / lithium toxicity")
            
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

                sel_renal_recovery = st.selectbox(
                    "Renal Recovery Status",
                    [
                        "Pending Assessment",
                        "Full Recovery",
                        "Partial Recovery",
                        "Currently HD dependent awaiting renal recovery by 8/52",
                        "No Recovery / Dialysis Dependent",
                    ],
                    key="sel_renal_recovery"
                )
                if sel_renal_recovery == "Currently HD dependent awaiting renal recovery by 8/52":
                    dt_renal_rec_852 = st.date_input("Awaiting Renal Recovery By (8/52 Date)", value=None, format="DD/MM/YYYY", key="dt_renal_rec_852")

            st.markdown("##### 📅 Next HD Schedule, Catheter Plan & AVF History")
            c_nhd1, c_nhd2, c_nhd3 = st.columns([1.1, 1.1, 1.3])
            with c_nhd1:
                sel_next_hd_day = st.selectbox("Next Estimated HD Day", ["Not Scheduled", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun", "Tmr / Tomorrow", "EOD"], key="sel_next_hd_day")
            with c_nhd2:
                dt_next_hd_date = st.date_input("Next Estimated HD Date", value=None, format="DD/MM/YYYY", key="dt_next_hd_date")
            with c_nhd3:
                chk_hd_regime_mod = st.checkbox("Regime to be modified later", value=bool(st.session_state.get("chk_hd_regime_mod", False)), key="chk_hd_regime_mod")

            c_cat1, c_cat2 = st.columns(2)
            with c_cat1:
                sel_next_cath_planned = st.selectbox("Next Catheter Planned?", ["No", "Yes"], key="sel_next_cath_planned")
                if sel_next_cath_planned == "Yes":
                    dt_next_cath_date = st.date_input("Planned Next Catheter Date", value=None, format="DD/MM/YYYY", key="dt_next_cath_date")
                    txt_next_cath_site = st.text_input("Planned Next Catheter Site", value=st.session_state.get("txt_next_cath_site", ""), key="txt_next_cath_site", placeholder="e.g. Right IJC / Permcath")
            with c_cat2:
                sel_hx_avf = st.selectbox("History of AVF?", ["No", "Yes"], key="sel_hx_avf")
                if sel_hx_avf == "Yes":
                    txt_hx_avf_detail = st.text_input("AVF Details (Site / Status)", value=st.session_state.get("txt_hx_avf_detail", ""), key="txt_hx_avf_detail", placeholder="e.g. Left BCF created 2024, functioning / failed")

            st.markdown("##### 🧾 Acute HD / SU Order Chart")
            if pd is not None:
                if "_hd_order_chart_seed" not in st.session_state:
                    st.session_state["_hd_order_chart_seed"] = [
                        {"Date": "", "HD/SU": "HD", "Hours": "", "UF": "", "Qb/Qd": "", "Heparin": "", "Dialysate": "", "Blood Transfusion": "", "Complications / Caution Next HD": ""},
                        {"Date": "", "HD/SU": "HD", "Hours": "", "UF": "", "Qb/Qd": "", "Heparin": "", "Dialysate": "", "Blood Transfusion": "", "Complications / Caution Next HD": ""},
                        {"Date": "", "HD/SU": "HD", "Hours": "", "UF": "", "Qb/Qd": "", "Heparin": "", "Dialysate": "", "Blood Transfusion": "", "Complications / Caution Next HD": ""},
                    ]
                _hd_df_init = pd.DataFrame(st.session_state["_hd_order_chart_seed"])
                _hd_df_edit = st.data_editor(
                    _hd_df_init,
                    num_rows="dynamic",
                    hide_index=True,
                    **_w_kw(True),
                    key=f"ed_hd_order_chart_{st.session_state.get('draft_restore_version', 0)}"
                )
                st.session_state["hd_order_chart_rows"] = _hd_df_edit.to_dict(orient="records")

            txt_caution_next_hd = st.text_input("Caution for Next HD (e.g. BP drop / bleeding / heparin-free)", value=st.session_state.get("txt_caution_next_hd", ""), key="txt_caution_next_hd", placeholder="e.g. Intradialytic hypotension (BP drop) — keep heparin-free, cautious UF")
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
        c_fl_dt, c_fl_cf = st.columns(2)
        with c_fl_dt:
            _active_fl_dt = st.date_input("Flowsheet Date (to log today's totals)", value=datetime.date.today(), format="DD/MM/YYYY", key="dt_fluid_intake_flowsheet")
        with c_fl_cf:
            num_prior_cum_balance = st.number_input(
                "Prior / Carried-Forward Accumulative Balance (mL)",
                min_value=-50000,
                max_value=50000,
                value=int(st.session_state.get("num_prior_cum_balance", 0) or 0),
                step=50,
                key="num_prior_cum_balance",
                help="Enter previous days' total accumulative balance (e.g. +850 or -400) if starting a fresh session without reloading a draft."
            )
        c_cf_since, c_cf_days = st.columns(2)
        with c_cf_since:
            dt_prior_cum_since = st.date_input(
                "Brought Over Since Date",
                value=None,
                format="DD/MM/YYYY",
                key="dt_prior_cum_since",
                help="Starting date of the carried-forward fluid balance."
            )
        with c_cf_days:
            num_prior_cum_days = int(st.number_input(
                "Over How Many Days (to divide mL/day)",
                min_value=0,
                max_value=180,
                value=int(st.session_state.get("num_prior_cum_days", 0) or 0),
                step=1,
                key="num_prior_cum_days",
                help="Enter the number of days covered by the brought-over balance to calculate average daily balance."
            ))
        if num_prior_cum_days > 0:
            _prior_avg_day = round(num_prior_cum_balance / num_prior_cum_days, 1)
            _since_lbl = f" since {dt_prior_cum_since.strftime('%d/%m/%Y')}" if dt_prior_cum_since else ""
            st.caption(f"Brought-over balance{_since_lbl}: **{num_prior_cum_balance:+d} mL** over **{num_prior_cum_days} day(s)** → **{_prior_avg_day:+.1f} mL/day**")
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
                st.caption("Select a **Flowsheet Date** above to save today's totals into the serial flowsheet.")
        with c_sv2:
            if flowsheet_entries and st.button("🗑️ Clear Flowsheet", key="btn_clear_fluid_flowsheet"):
                st.session_state["fluid_flowsheet_entries"] = {}
                st.rerun()

        # Build sorted flowsheet including live preview for active date
        _display_entries = dict(flowsheet_entries)
        if _active_fl_key and (calc_total_input > 0 or calc_total_output > 0):
            _display_entries[_active_fl_key] = {"input": calc_total_input, "output": calc_total_output}

        _sorted_dates = sorted(_display_entries.keys())
        _running_cum = int(num_prior_cum_balance)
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
            _final_cum_bal = _running_cum if _sorted_dates else (int(num_prior_cum_balance) + calc_net_balance)
            _total_bal_days = int(num_prior_cum_days) + (len(_sorted_dates) if _sorted_dates else 1)
            if int(num_prior_cum_days) > 0:
                _overall_avg = round(_final_cum_bal / _total_bal_days, 1)
                st.metric("Accumulative Balance", f"{_final_cum_bal:+g} mL", delta=f"{_overall_avg:+.1f} mL/day over {_total_bal_days}d")
            else:
                st.metric("Accumulative Balance", f"{_final_cum_bal:+g} mL")
        st.session_state["num_io_cum_balance"] = _final_cum_bal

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

        # DXT TOP-UP CHART (EDITABLE)
        st.markdown("#### 💉 DXT Top-Up Chart (Editable)")
        sel_rapid_insulin = st.selectbox("Insulin Type", ["SC Actrapid", "SC Novorapid"], key="sel_dxt_insulin")
        sel_dxt_chart = st.selectbox("Chart Type", ["Chart 1", "Chart 2", "Custom"], key="sel_dxt_chart")
        if sel_dxt_chart == "Chart 1":
            st.caption("Edit units directly for each DXT band (auto-syncs to summaries):")
            dc1, dc2, dc3, dc4 = st.columns(4)
            dc1.number_input("8–12 mmol/L (units)", min_value=0, max_value=30, value=int(st.session_state.get("dxt_c1_a", 0) or 0), step=1, key="dxt_c1_a")
            dc2.number_input("12.1–16 mmol/L (units)", min_value=0, max_value=30, value=int(st.session_state.get("dxt_c1_b", 6) or 6), step=1, key="dxt_c1_b")
            dc3.number_input("16.1–20 mmol/L (units)", min_value=0, max_value=30, value=int(st.session_state.get("dxt_c1_c", 8) or 8), step=1, key="dxt_c1_c")
            dc4.number_input("20.1–24 mmol/L (units)", min_value=0, max_value=30, value=int(st.session_state.get("dxt_c1_d", 10) or 10), step=1, key="dxt_c1_d")
            st.caption("> 24 mmol/L: **Inform MO**")
        elif sel_dxt_chart == "Chart 2":
            st.caption("Edit units directly for each DXT band (auto-syncs to summaries):")
            dc1, dc2, dc3 = st.columns(3)
            dc1.number_input("8–14 mmol/L (units)", min_value=0, max_value=30, value=int(st.session_state.get("dxt_c2_a", 4) or 4), step=1, key="dxt_c2_a")
            dc2.number_input("14.1–20 mmol/L (units)", min_value=0, max_value=30, value=int(st.session_state.get("dxt_c2_b", 6) or 6), step=1, key="dxt_c2_b")
            dc3.number_input("20.1–24 mmol/L (units)", min_value=0, max_value=30, value=int(st.session_state.get("dxt_c2_c", 8) or 8), step=1, key="dxt_c2_c")
            st.caption("> 24 mmol/L: **Inform MO**")
        else:
            txt_dxt_custom = st.text_area("Custom DXT Top-Up Scale Details", value="", key="txt_dxt_custom")

        st.markdown("---")

        # 2. NURSING CARE & GENERAL WARD ORDERS
        st.markdown("### 🩺 2. Nursing Care & General Ward Orders")
        chk_so_vte = st.checkbox("VTE Prophylaxis Ordered", value=False, key="chk_so_vte")
        so_vte_detail = st.text_input("VTE Prophylaxis Details", value="", key="sel_so_vte_detail", placeholder="e.g. LMWH 5000u BD / SC Enoxaparin 40mg OD")
        chk_supp_lphysio = st.checkbox("Limb Physiotherapy / Early Mobilisation", value=False, key="chk_supp_lphysio")
        chk_supp_restbed = st.checkbox("Rest in Bed / Position Changes", value=False, key="chk_supp_restbed")
        txt_ward_spec_plan = st.text_area(
            "Specific Plan (free text — extra ward round plans)",
            value=st.session_state.get("txt_ward_spec_plan", ""),
            key="txt_ward_spec_plan",
            height=110,
            placeholder="e.g.\n- HD 2 hr SU 2 hr today\n- USG Doppler Rt LL\n- Keep heparin-free, cautious UF"
        )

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
        _o2_modes_list = [
            "Room Air",
            "Nasal Cannula (NC)",
            "Venturi Mask",
            "High Flow Mask (HFM)",
            "High Flow Nasal Cannula (HFNC)",
            "Non-Invasive Ventilation (NIV / BiPAP / CPAP)",
            "Mechanical Ventilation (ETT / Intubated)"
        ]
        def _rank_o2_mode(_m_raw):
            _s = str(_m_raw or "").lower()
            if any(k in _s for k in ["ett", "intub", "mechanical", "mv", "simv", "pcv", "vcv"]): return 6
            if any(k in _s for k in ["niv", "bipap", "cpap"]): return 5
            if "hfnc" in _s or "high flow nasal" in _s: return 4
            if any(k in _s for k in ["hfm", "vmo", "high flow mask", "nrbm", "non-rebreather"]): return 3
            if "venturi" in _s or "fm" in _s or "face mask" in _s: return 2
            if "nc" in _s or "nasal" in _s: return 1
            return 0

        _o2_candidates = list(st.session_state.get("o2_trend_history", []) or [])
        _cur_o2_m = st.session_state.get("resp_curr_modality", "")
        _cur_o2_f = float(st.session_state.get("resp_curr_fio2", 0) or 0)
        if (_cur_o2_m and _cur_o2_m != "Not recorded") or _cur_o2_f > 0:
            _o2_candidates.append({"modality": _cur_o2_m, "fio2": _cur_o2_f})

        if _o2_candidates:
            _best_o2 = max(_o2_candidates, key=lambda x: (_rank_o2_mode(x.get("modality", "")), float(x.get("fio2", 0) or 0)))
            _best_mode_idx = _rank_o2_mode(_best_o2.get("modality", ""))
            _best_mode_val = _o2_modes_list[_best_mode_idx]
            _best_fio2_num = float(_best_o2.get("fio2", 0) or 0)
            _best_fio2_str = f"FiO2 {_best_fio2_num:g}%" if _best_fio2_num > 0 else ""
            if _best_mode_val and (st.session_state.get("sel_max_o2", "Room Air") == "Room Air" or st.session_state.get("sel_max_o2") == st.session_state.get("_last_auto_max_o2")):
                if _best_mode_idx > 0:
                    st.session_state["sel_max_o2"] = _best_mode_val
                    st.session_state["_last_auto_max_o2"] = _best_mode_val
            if _best_fio2_str and (not str(st.session_state.get("txt_max_fio2", "") or "").strip() or st.session_state.get("txt_max_fio2") == st.session_state.get("_last_auto_max_fio2")):
                st.session_state["txt_max_fio2"] = _best_fio2_str
                st.session_state["_last_auto_max_fio2"] = _best_fio2_str

        col_ho1, col_ho2 = st.columns(2)
        with col_ho1:
            sel_max_o2 = st.selectbox(
                "Highest Oxygen Mode",
                _o2_modes_list,
                key="sel_max_o2"
            )
            txt_max_fio2 = st.text_input("Highest FiO2 / Flow Rate", value=st.session_state.get("txt_max_fio2", ""), key="txt_max_fio2", placeholder="Auto-filled from Oxygen Trend log")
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
        _ino_hist = list(st.session_state.get("ino_trend_history", []) or [])
        _auto_ino_agents = ", ".join([x for x in (st.session_state.get("mult_inotropes_ward", []) or []) if x and x != "Nil / None"])
        _auto_ino_dose = ""
        if _ino_hist:
            _best_ino = max(_ino_hist, key=lambda x: float(x.get("dose_score", 0) or 0))
            if _best_ino.get("agents") and _best_ino.get("agents") != "-":
                _auto_ino_agents = _best_ino["agents"]
            if _best_ino.get("dose") and _best_ino.get("dose") != "-":
                _auto_ino_dose = _best_ino["dose"]
        else:
            _auto_ino_dose = (st.session_state.get("txt_plan_ino_final_dose", "") or "").strip() or (st.session_state.get("txt_plan_ino_init_dose", "") or "").strip()

        if _auto_ino_agents and (not str(st.session_state.get("txt_high_ino_agents", "") or "").strip() or st.session_state.get("txt_high_ino_agents") == st.session_state.get("_last_auto_ino_agents")):
            st.session_state["txt_high_ino_agents"] = _auto_ino_agents
            st.session_state["_last_auto_ino_agents"] = _auto_ino_agents
        if _auto_ino_dose and (not str(st.session_state.get("txt_high_ino_dosages", "") or "").strip() or st.session_state.get("txt_high_ino_dosages") == st.session_state.get("_last_auto_ino_dosages")):
            st.session_state["txt_high_ino_dosages"] = _auto_ino_dose
            st.session_state["_last_auto_ino_dosages"] = _auto_ino_dose

        c_hi1, c_hi2 = st.columns(2)
        with c_hi1:
            txt_high_ino_agents = st.text_input("Highest Inotrope / Vasopressor Agent(s)", value=st.session_state.get("txt_high_ino_agents", ""), key="txt_high_ino_agents", placeholder="Auto-filled from Section 8 / Inotrope Trend Log")
            txt_high_ino_dosages = st.text_input("Highest Dosages & Infusion Rates", value=st.session_state.get("txt_high_ino_dosages", ""), key="txt_high_ino_dosages", placeholder="Auto-filled from Section 8 / Inotrope Trend Log")
            txt_high_ino_duration = st.text_input("Duration on Inotropes / Vasopressors", value=st.session_state.get("txt_high_ino_duration", ""), key="txt_high_ino_duration", placeholder="e.g. 36 hours / 2 days")
            txt_high_ino_indication = st.text_input("Indication", value=st.session_state.get("txt_high_ino_indication", ""), key="txt_high_ino_indication", placeholder="e.g. Septic shock / Cardiogenic shock")
        with c_hi2:
            dt_ino_off_milestone = st.date_input("Off Inotropes When (Date)", value=None, format="DD/MM/YYYY", key="dt_ino_off_milestone")
            sel_ino_hct = st.selectbox("Any Hydrocortisone (HCT) Given?", ["No", "Yes"], key="sel_ino_hct")
            if sel_ino_hct == "Yes":
                txt_ino_hct_details = st.text_input("HCT Dose & Duration", value=st.session_state.get("txt_ino_hct_details", ""), key="txt_ino_hct_details", placeholder="e.g. IV Hydrocortisone 50mg QID for refractory shock")
            txt_ino_complications = st.text_input("Any Complications", value=st.session_state.get("txt_ino_complications", ""), key="txt_ino_complications", placeholder="e.g. None / Digital ischemia / Tachyarrhythmia / Extravasation")

        # Auto-retrieve live Pre & Post hemodynamic summary from Section 8 (force-syncs when blank or auto-tracked!)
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

        if _pre_auto_str and (not str(st.session_state.get("txt_high_ino_pre_vs", "") or "").strip() or st.session_state.get("txt_high_ino_pre_vs") == st.session_state.get("_last_auto_pre_vs")):
            st.session_state["txt_high_ino_pre_vs"] = _pre_auto_str
            st.session_state["_last_auto_pre_vs"] = _pre_auto_str
        if _post_auto_str and (not str(st.session_state.get("txt_high_ino_post_vs", "") or "").strip() or st.session_state.get("txt_high_ino_post_vs") == st.session_state.get("_last_auto_post_vs")):
            st.session_state["txt_high_ino_post_vs"] = _post_auto_str
            st.session_state["_last_auto_post_vs"] = _post_auto_str

        c_vs1, c_vs2 = st.columns(2)
        with c_vs1:
            txt_high_ino_pre_vs = st.text_input("Pre-Inotrope Vitals (VS / SI / DSI / MAP / DBP)", value=st.session_state.get("txt_high_ino_pre_vs", ""), key="txt_high_ino_pre_vs", placeholder="Auto-filled from Section 8 when entered")
        with c_vs2:
            txt_high_ino_post_vs = st.text_input("Post-Inotrope Vitals (VS / SI / DSI / MAP / DBP)", value=st.session_state.get("txt_high_ino_post_vs", ""), key="txt_high_ino_post_vs", placeholder="Auto-filled from Section 8 when entered")

        st.markdown("---")

        # 4. SECTION 13: Optional manual override (live First Review is already in Tab 8)
        with st.expander("📝 Optional Manual Note Override (First Review is already live in Tab 8)", expanded=False):
            st.caption("Use **Tab 8** for the live auto-generated First Ward Review & Copy button. Only type here if you want to keep a separate custom draft note.")
            txt_wr_first_sec13 = st.text_area(
                "Ward First Review Note (Edit / Customise)",
                value=st.session_state.get("txt_wr_first_sec13", st.session_state.get("txt_wr_first", "")),
                key="txt_wr_first_sec13",
                height=200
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

            # D. DISCHARGE INSULIN REGIME (same structure as Pre-Admission)
            st.markdown("#### D. Discharge Insulin Regimen")
            chk_dis_insulin = st.checkbox("Prescribe Insulin on Discharge?", value=st.session_state.get("chk_dis_insulin", False), key="chk_dis_insulin")
            if chk_dis_insulin:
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
                di1, di2, di3 = st.columns([1.5, 1, 1])
                dis_ins_t1 = di1.selectbox("Discharge Insulin Type #1", insulin_types, key="sel_dis_ins_t1")
                dis_ins_d1 = di2.text_input("Dose #1", value=st.session_state.get("txt_dis_ins_d1", ""), key="txt_dis_ins_d1", placeholder="e.g. 8 units")
                dis_ins_f1 = di3.selectbox("Frequency #1", insulin_freq, key="sel_dis_ins_f1")

                di4, di5, di6 = st.columns([1.5, 1, 1])
                dis_ins_t2 = di4.selectbox("Discharge Insulin Type #2 (Optional)", ["None"] + insulin_types, key="sel_dis_ins_t2")
                dis_ins_d2 = di5.text_input("Dose #2", value=st.session_state.get("txt_dis_ins_d2", ""), key="txt_dis_ins_d2", placeholder="e.g. 6 units")
                dis_ins_f2 = di6.selectbox("Frequency #2", insulin_freq, key="sel_dis_ins_f2")

                _dis_ins_parts = []
                if dis_ins_t1 and dis_ins_d1.strip():
                    _dis_ins_parts.append(f"{dis_ins_t1} {dis_ins_d1.strip()} {dis_ins_f1}")
                if dis_ins_t2 != "None" and dis_ins_d2.strip():
                    _dis_ins_parts.append(f"{dis_ins_t2} {dis_ins_d2.strip()} {dis_ins_f2}")
                if _dis_ins_parts:
                    _dis_ins_reg = " + ".join(_dis_ins_parts)
                    confirmed_discharge_meds.append({
                        "original": "Insulin Regimen",
                        "regimen": _dis_ins_reg,
                        "decision": "Discharge insulin regimen",
                        "reason": ""
                    })
                    st.success(f"Confirmed discharge insulin: {_dis_ins_reg}")
                else:
                    st.warning("Enter dose for at least Discharge Insulin Type #1.")
            st.markdown("---")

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
            "6. Patient Discharge Summary (Short & Concise)",
            "7. Referral Letter to Klinik Kesihatan (KK) — Continuation of Care"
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

    if "7. Referral Letter to Klinik Kesihatan" in sel_summary_format:
        st.markdown("#### 🏥 Klinik Kesihatan (KK) Continuation-of-Care Template")
        _kk_c1, _kk_c2 = st.columns([1.2, 2.0])
        with _kk_c1:
            txt_kk_name = st.text_input(
                "Target Klinik Kesihatan",
                value=st.session_state.get("txt_kk_name", "Klinik Kesihatan"),
                key="txt_kk_name",
                placeholder="e.g. KK Bukit Mertajam / KK Berapit"
            )
        with _kk_c2:
            mult_kk_templates = st.multiselect(
                "Select KK Continuation-of-Care Case(s):",
                [
                    "CKD Stage 3 & below (stable RP, not keen for HD)",
                    "HFrEF (awaiting / post cardiac intervention, optimised HF at MOPD/AIM)",
                    "HFpEF (no active cardiac intervention, for CV optimization)",
                    "Recent viral pneumonia with respiratory failure (for symptom & comorbidity F/U)",
                    "DM / HTN / Dyslipidemia (stable, no active issues)",
                    "Post poisoning / snake bite (for primary healthcare F/U)",
                ],
                default=st.session_state.get("mult_kk_templates", []),
                key="mult_kk_templates"
            )
        txt_kk_extra_plan = st.text_input(
            "Additional KK Instructions / Review Interval (Optional)",
            value=st.session_state.get("txt_kk_extra_plan", ""),
            key="txt_kk_extra_plan",
            placeholder="e.g. Review RP & BP in 2–4 weeks, repeat FBC/LFT prior to visit"
        )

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

    _dni_sel = list(ss.get("mult_dni_allowed_interventions", []) or [])
    _dni_rmk = str(ss.get("txt_dni_remarks", "") or "").strip()
    if _dni_sel:
        resus_extra = list(resus_extra or [])
        for _item in _dni_sel:
            if _item == "Remarks" and _dni_rmk:
                resus_extra.append(f"Remarks: {_dni_rmk}")
            elif _item != "Remarks" and _item not in resus_extra:
                resus_extra.append(_item)
    resus_extra_str = ", ".join(resus_extra) if resus_extra else "NIL specified"
    uf_vol_val = ss.get('num_accum_net_fluid', 0)
    dial_str = f"{dialysis_needed if dialysis_needed else 'No / Nil'}"
    if dialysis_needed == 'Yes':
        _rrt_bits = [f"Mode: {dialysis_mode if dialysis_mode else 'N/A'}", f"Accum UF: {uf_vol_val} mL"]
        _rr_lbl = str(renal_recovery or "").strip()
        if _rr_lbl == "Currently HD dependent awaiting renal recovery by 8/52":
            _d852 = ss.get("dt_renal_rec_852")
            _d852_s = _d852.strftime("%d/%m/%Y") if _d852 and hasattr(_d852, "strftime") else "date pending"
            _rrt_bits.append(f"Recovery: {_rr_lbl} dated {_d852_s}")
        elif _rr_lbl:
            _rrt_bits.append(f"Recovery: {_rr_lbl}")
        _nhd_day = str(ss.get("sel_next_hd_day", "Not Scheduled") or "")
        _nhd_dt = ss.get("dt_next_hd_date")
        if _nhd_day != "Not Scheduled" or _nhd_dt:
            _nhd_s = _nhd_day if _nhd_day != "Not Scheduled" else ""
            if _nhd_dt and hasattr(_nhd_dt, "strftime"):
                _nhd_s = (f"{_nhd_s} ({_nhd_dt.strftime('%d/%m/%Y')})").strip()
            if ss.get("chk_hd_regime_mod", False):
                _nhd_s += " [regime to be modified later]"
            _rrt_bits.append(f"Next HD: {_nhd_s}")
        _lout_dt = ss.get("dt_line_out")
        if _lout_dt and hasattr(_lout_dt, "strftime"):
            _rrt_bits.append(f"Catheter Removed: {_lout_dt.strftime('%d/%m/%Y')}")
        if ss.get("sel_next_cath_planned", "No") == "Yes":
            _nc_dt = ss.get("dt_next_cath_date")
            _nc_dt_s = _nc_dt.strftime("%d/%m/%Y") if _nc_dt and hasattr(_nc_dt, "strftime") else "TBC"
            _nc_site = str(ss.get("txt_next_cath_site", "") or "").strip() or "site TBC"
            _rrt_bits.append(f"Next Catheter Planned: {_nc_dt_s} @ {_nc_site}")
        if ss.get("sel_hx_avf", "No") == "Yes":
            _avf_d = str(ss.get("txt_hx_avf_detail", "") or "").strip() or "Yes"
            _rrt_bits.append(f"H/O AVF: {_avf_d}")
        _caut_hd = str(ss.get("txt_caution_next_hd", "") or "").strip()
        if _caut_hd:
            _rrt_bits.append(f"Caution Next HD: {_caut_hd}")
        dial_str += " (" + ", ".join(_rrt_bits) + ")"
        _hd_rows = ss.get("hd_order_chart_rows", []) or []
        _hd_filled = []
        for _hr in _hd_rows:
            if isinstance(_hr, dict) and any(str(_hr.get(_ck, "") or "").strip() for _ck in ("Date", "Hours", "UF", "Qb/Qd", "Heparin", "Dialysate", "Complications / Caution Next HD")):
                _hd_parts = [f"{_ck}: {str(_hr.get(_ck, '')).strip()}" for _ck in ("Date", "HD/SU", "Hours", "UF", "Qb/Qd", "Heparin", "Dialysate", "Blood Transfusion", "Complications / Caution Next HD") if str(_hr.get(_ck, "") or "").strip()]
                if _hd_parts:
                    _hd_filled.append("  • " + " | ".join(_hd_parts))
        if _hd_filled:
            dial_str += "\nHD Chart:\n" + "\n".join(_hd_filled)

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
        loc_val = ss.get('sel_gcs_loc', 'Nil / Not Applicable')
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

        def _fmt_dt_val(_d):
            if not _d:
                return ""
            if hasattr(_d, "strftime"):
                return _d.strftime("%d/%m/%Y")
            return str(_d)

        def _get_procs_done_lines():
            _items = []
            _defs = [
                ("chk_proc_pleural", "Pleural Tap / ICD", ["sel_pleural_drain_type", "txt_pleural_remarks"], ["dt_pleural_in", "dt_pleural_out"]),
                ("chk_proc_pericardio", "Pericardiocentesis", ["txt_pericardio_remarks"], ["dt_pericardio"]),
                ("chk_proc_ascitic", "Peritoneal Drainage / Paracentesis", ["txt_ascitic_remarks"], ["dt_ascitic_in", "dt_ascitic_out"]),
                ("chk_proc_lumbar", "Lumbar Puncture (LP)", ["txt_lp_remarks"], ["dt_lp"]),
                ("chk_proc_bmat", "BMAT", ["txt_bmat_remarks"], ["dt_bmat"]),
                ("chk_proc_cvl", "Central Venous Line (CVL)", ["txt_cvl_remarks"], ["dt_cvl_in", "dt_cvl_out"]),
                ("chk_proc_plex", "Plasma Exchange (PLEX)", ["txt_plex_remarks"], ["dt_plex_start", "dt_plex_end"]),
                ("chk_proc_others", "Other Procedure", ["txt_proc_others"], []),
            ]
            for _ck, _lbl, _tkeys, _dkeys in _defs:
                if ss.get(_ck, False):
                    _dts = [d for d in (_fmt_dt_val(ss.get(dk)) for dk in _dkeys) if d]
                    _rmks = [str(ss.get(tk, "") or "").strip() for tk in _tkeys if str(ss.get(tk, "") or "").strip()]
                    _line = f"• {_lbl}"
                    if _dts:
                        _line += f" ({' → '.join(_dts)})"
                    if _rmks:
                        _line += f": {' | '.join(_rmks)}"
                    _items.append(_line)
            return "\n".join(_items)

        def _get_rrt_lines():
            if ss.get("sel_dialysis_needed", "No") != "Yes":
                return ""
            _parts = []
            _mode = ss.get("sel_dialysis_mode", "")
            _inds = list(ss.get("mult_rrt_indications", []) or [])
            _rrt_oth = str(ss.get("txt_rrt_ind_others", "") or "").strip()
            if "Others" in _inds and _rrt_oth:
                _inds = [f"Others ({_rrt_oth})" if _x == "Others" else _x for _x in _inds]
            _site = ss.get("sel_vascatheter", "")
            _lin = _fmt_dt_val(ss.get("dt_line_in"))
            _lout = _fmt_dt_val(ss.get("dt_line_out"))
            _hs = _fmt_dt_val(ss.get("dt_hd_start"))
            _hc = _fmt_dt_val(ss.get("dt_hd_complete"))
            _uf = ss.get("num_dialysis_uf", 0) or 0
            _rmk = str(ss.get("txt_sec10_others", "") or "").strip()
            if _mode: _parts.append(f"Mode: {_mode}")
            if _inds: _parts.append(f"Indication: {', '.join(_inds)}")
            if _site and _site != "None / Not Applicable": _parts.append(f"Access: {_site}")
            if _lin or _lout: _parts.append(f"Line: {_lin or '?'} → {_lout or 'in situ'}")
            if _hs or _hc: _parts.append(f"RRT Dates: {_hs or '?'} → {_hc or 'ongoing'}")
            if _uf: _parts.append(f"UF: {_uf} mL")
            if _rmk: _parts.append(_rmk)
            return " | ".join(_parts)

        def _get_highest_milestones_text():
            _ml = []
            _o2_mode = ss.get("sel_max_o2", "Room Air")
            _o2_fio2 = str(ss.get("txt_max_fio2", "") or "").strip()
            _o2_set = str(ss.get("txt_o2_other_setting", "") or "").strip()
            _o2_dur = str(ss.get("txt_o2_duration", "") or "").strip()
            _o2_team = str(ss.get("txt_o2_team", "") or "").strip()
            _o2_pre = str(ss.get("txt_o2_pre_abg", "") or "").strip()
            _o2_post = str(ss.get("txt_o2_post_abg", "") or "").strip()
            _o2_wto = str(ss.get("txt_o2_wean_to", "") or "").strip()
            _o2_wdt = _fmt_dt_val(ss.get("dt_o2_weaned"))
            _o2_det = str(ss.get("txt_o2_weaned_detail", "") or "").strip()
            _o2_conc = ss.get("sel_o2_conc", "No")
            _o2_conc_det = str(ss.get("txt_o2_conc_dur", "") or "").strip()
            _o2_bits = [f"Highest O2: {_o2_mode}"]
            if _o2_fio2: _o2_bits.append(f"FiO2/Flow: {_o2_fio2}")
            if _o2_set: _o2_bits.append(f"Settings: {_o2_set}")
            if _o2_dur: _o2_bits.append(f"Duration: {_o2_dur}")
            if _o2_team: _o2_bits.append(f"Team: {_o2_team}")
            if _o2_pre or _o2_post: _o2_bits.append(f"ABG Pre: {_o2_pre or '-'} / Post: {_o2_post or '-'}")
            if _o2_wto: _o2_bits.append(f"Weaned to: {_o2_wto}")
            if _o2_wdt: _o2_bits.append(f"Weaned to RA: {_o2_wdt}")
            if _o2_det: _o2_bits.append(_o2_det)
            if _o2_conc == "Yes": _o2_bits.append(f"Home O2 Concentrator: YES ({_o2_conc_det or 'details TBD'})")
            _ml.append("• " + " | ".join(_o2_bits))

            _hi_ag = str(ss.get("txt_high_ino_agents", "") or "").strip()
            _hi_ds = str(ss.get("txt_high_ino_dosages", "") or "").strip()
            _hi_du = str(ss.get("txt_high_ino_duration", "") or "").strip()
            _hi_in = str(ss.get("txt_high_ino_indication", "") or "").strip()
            _hi_off = _fmt_dt_val(ss.get("dt_ino_off_milestone"))
            _hi_hct = ss.get("sel_ino_hct", "No")
            _hi_hct_det = str(ss.get("txt_ino_hct_details", "") or "").strip()
            _hi_cmp = str(ss.get("txt_ino_complications", "") or "").strip()
            _hi_pre_vs = str(ss.get("txt_high_ino_pre_vs", "") or "").strip()
            _hi_post_vs = str(ss.get("txt_high_ino_post_vs", "") or "").strip()
            if _hi_ag or _hi_ds or _hi_du or _hi_in:
                _ibits = [f"Highest Inotropes/Vasopressors: {_hi_ag or 'Yes'}"]
                if _hi_ds: _ibits.append(f"Dose: {_hi_ds}")
                if _hi_du: _ibits.append(f"Duration: {_hi_du}")
                if _hi_in: _ibits.append(f"Indication: {_hi_in}")
                if _hi_off: _ibits.append(f"Off: {_hi_off}")
                if _hi_hct == "Yes": _ibits.append(f"HCT: Yes ({_hi_hct_det or 'given'})")
                if _hi_cmp: _ibits.append(f"Complications: {_hi_cmp}")
                if _hi_pre_vs: _ibits.append(f"Pre VS: {_hi_pre_vs}")
                if _hi_post_vs: _ibits.append(f"Post VS: {_hi_post_vs}")
                _ml.append("• " + " | ".join(_ibits))
            else:
                _ml.append("• Highest Inotropes/Vasopressors: Nil / None")
            return "\n".join(_ml)

        _ed_parts = []
        if locals().get("int_o2"): _ed_parts.append(f"O2: {int_o2}{f' ({int_o2_remarks})' if locals().get('int_o2_remarks') else ''}")
        if locals().get("int_fluids"): _ed_parts.append(f"Fluids: {int_fluids}")
        if locals().get("int_inotropes"): _ed_parts.append(f"Inotropes: {int_inotropes}")
        if locals().get("int_abx"): _ed_parts.append(f"ABX: {int_abx}")
        if locals().get("int_other"): _ed_parts.append(str(int_other))
        _ed_procs = ss.get("mult_ed_procedures", []) or []
        if _ed_procs:
            _ed_prmk = str(ss.get("txt_ed_proc_remarks", "") or "").strip()
            _ed_parts.append(f"Procedures: {', '.join(_ed_procs)}" + (f" ({_ed_prmk})" if _ed_prmk else ""))
        if ss.get("chk_ed_thrombolysis", False):
            _ed_ti = ss.get("sel_ed_thromb_ind", "")
            _ed_ta = str(ss.get("txt_ed_thromb_agent", "") or "").strip()
            _ed_parts.append(f"Thrombolysis ({_ed_ti}): {_ed_ta or 'given'}")
        _ed_interventions_str = " | ".join([p for p in _ed_parts if p.strip()]) or str(ss.get("txt_initial_interventions", "") or "").strip() or "NIL"
        _main_pres_str = str(locals().get("presentation", "") or ss.get("txt_presentation", "") or "").strip() or "NIL"

        _hdr_block = (
            "================================================================================\n"
            f" {review_title} [{review_date_val}]\n"
            "================================================================================\n\n"
            f"Patient Name: {patient_name or 'NIL'} | RN/MRN: {rn_mrn or 'NIL'} | Ward/Bed: {ward_bed or 'NIL'}\n"
            f"MO in Charge: {ss.get('txt_mo_in_charge', '') or 'NIL'} | Specialist in Charge: {ss.get('txt_spec_in_charge', '') or 'NIL'}\n"
            f"AIM Physician: {vmo_name or 'Dr. Carmen Koay Gaik Bee'} | Subspecialty: {subspec_team or 'NIL'}\n"
            "--------------------------------------------------------------------------------\n\n"
        )

        # ---- FORMAT A: FIRST WARD REVIEW ----
        if is_first:
            summary_text = (
                _hdr_block
                + "1. PROBLEM LIST (Primary → Secondary → Comorbidities):\n"
                + f"{num_prob_str}\n\n"
                + "2. MAIN PRESENTATION:\n"
                + f"{_main_pres_str}\n\n"
                + "3. ACUTE INTERVENTIONS IN ED:\n"
                + f"{_ed_interventions_str}\n\n"
                + "4. GENERAL CONDITION IN WARD (Tab 6A–E):\n"
                + f"• General Condition: {loc_val} (GCS {gcs_val}/15), Color: {color_val}, Resp Pattern: {resp_s}\n"
                + f"• Examination (O/E): {exam_val if exam_val else 'Alert, pink. Chest clear, CVS S1 S2, Abdomen soft.'}\n"
                + f"• Hemodynamics: HR {ss.get('num_hr_bpm', 0)} bpm | BP {ss.get('num_sbp_mmHg', 0)}/{ss.get('num_dbp_mmHg', 0)} mmHg (MAP {calc_map} mmHg [{m_stat}]) | SI {calc_shock_index} | CRT {ss.get('num_crt_sec', 0.0)}s | Lactate {ss.get('num_serum_lactate', 0.0)} mmol/L\n"
                + f"• Inotropes / Vasopressors:{inotropes_phrase}\n"
                + f"• Oxygen & Respiratory: RR {ss.get('num_rr_min', 0)}/min | SpO2 {ss.get('num_spo2_pct', 0)}% (FiO2 {ss.get('num_fio2_pct', 21)}%, P/F {calc_pf_ratio}, ROX {calc_rox_index}, ROX-HR {calc_rox_hr_index}, ΔROX {calc_delta_rox:+.2f}) | pH {ss.get('num_abg_ph', 7.40)}\n"
                + f"• DXT: {ss.get('txt_dxt', '') or 'NIL'} | Ketone: {ss.get('txt_ketone', '') or 'NIL'} | U/O: {ss.get('txt_uo', '') or 'NIL'}\n"
                + (f"• POCUS: {pocus_summary}\n" if pocus_summary else "")
                + f"• Resuscitation Directive: {resus_code_selected or 'Full Code'} | {resus_notes or 'Full active ward management'}\n"
                + f"• Active Meds: {meds_summary_str}\n\n"
                + "5. MANAGEMENT PLAN & PLANNED INVESTIGATIONS:\n"
                + f"• Respiratory: {plan_resp_val}\n"
                + f"• Circulatory / Inotropes: {plan_cvs_val}\n"
                + f"• Fluid Strategy: {plan_fluid_val}\n"
                + f"• Glycemic Control: {plan_dm_val}\n"
                + f"• Antibiotics: {plan_abx_val}\n"
                + f"• Planned Repeat Labs: {labs_p_str}\n"
                + f"• Planned Repeat Imaging: {img_p_str}\n"
            )

        # ---- FORMAT B: FOLLOW-UP WARD REVIEW ----
        elif is_fu:
            _fu_notes = str(ss.get("selected_followup_notes", "") or "").strip()
            _cxr_latest = str(ss.get("txt_cxr", "") or ss.get("txt_latest_cxr", "") or "").strip()
            _med_adj_rmk = str(ss.get("txt_med_adj_remarks", "") or "").strip()
            _changed_lines = []
            if ss.get("num_hr_bpm", 0) or ss.get("num_sbp_mmHg", 0):
                _changed_lines.append(f"• Vitals: HR {ss.get('num_hr_bpm', 0)} | BP {ss.get('num_sbp_mmHg', 0)}/{ss.get('num_dbp_mmHg', 0)} (MAP {calc_map}) | SI {calc_shock_index}")
            if ss.get("num_spo2_pct", 0):
                _changed_lines.append(f"• Oxygen: SpO2 {ss.get('num_spo2_pct', 0)}% on FiO2 {ss.get('num_fio2_pct', 21)}% | RR {ss.get('num_rr_min', 0)}/min")
            if ino_needed == "Yes" and active_ino_list:
                _changed_lines.append(f"• Inotropes: {', '.join(active_ino_list)} ({plan_ino_act})")
            if exam_val:
                _changed_lines.append(f"• O/E Changes: {exam_val}")

            summary_text = (
                _hdr_block
                + "1. PROBLEM LIST:\n"
                + f"{num_prob_str}\n\n"
                + "2. WARD PROGRESS:\n"
                + f"{_fu_notes or 'No specific progress notes recorded.'}\n\n"
            )
            if _changed_lines:
                summary_text += "3. TAB 6A–E UPDATES (Changes Only):\n" + "\n".join(_changed_lines) + "\n\n"
            if latest_ix_str.strip() or _cxr_latest:
                summary_text += "4. LATEST LAB IX & CXR:\n"
                if latest_ix_str.strip():
                    summary_text += f"{latest_ix_str}\n"
                if _cxr_latest:
                    summary_text += f"• Latest CXR: {_cxr_latest}\n"
                summary_text += "\n"
            if pocus_summary:
                summary_text += f"5. POCUS SUMMARY:\n{pocus_summary}\n\n"
            if _med_adj_rmk:
                summary_text += f"6. MEDICATION ADJUSTMENTS:\n• {_med_adj_rmk}\n\n"
            summary_text += (
                "7. PLANNED DISCHARGE:\n"
                + f"• Target Discharge Date: {plan_dis_date if plan_dis_date else 'KIV stability'}\n"
                + f"• Continued Follow-Up: {plan_dis_fup or 'NIL'}\n"
            )

        # ---- FORMAT C: PREDISCHARGE WARD REVIEW ----
        else:
            _procs_txt = _get_procs_done_lines()
            _res_issue = str(ss.get("txt_residual_issues", "") or ss.get("txt_residual_issue", "") or ss.get("txt_pending_issues", "") or "").strip()
            summary_text = (
                _hdr_block
                + "1. PROBLEM LIST:\n"
                + f"{num_prob_str}\n\n"
                + "2. WARD PROGRESS — HIGHEST OXYGEN & INOTROPES:\n"
                + f"{_get_highest_milestones_text()}\n\n"
            )
            if _procs_txt:
                summary_text += f"3. PROCEDURES DONE:\n{_procs_txt}\n\n"
            summary_text += (
                "4. FINALISED PATIENT MEDICATIONS:\n"
                + _get_confirmed_discharge_meds_summary(st.session_state) + "\n\n"
                + "5. LONG-TERM PLAN:\n"
                + f"• Target Discharge Date: {plan_dis_date if plan_dis_date else 'Predischarge'}\n"
                + f"• Follow-Up: {plan_dis_fup or 'AIM Rapid Review / KK / Subspecialty as arranged'}\n\n"
            )
            if _res_issue:
                summary_text += f"6. RESIDUAL ISSUES:\n• {_res_issue}\n\n"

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
            f"Inotropes: {ino_acute_str}"
            + (f" | ED Procedures: {', '.join(ss.get('mult_ed_procedures', []))}" + (f" ({ss.get('txt_ed_proc_remarks', '').strip()})" if ss.get('txt_ed_proc_remarks', '').strip() else "") if ss.get('mult_ed_procedures') else "")
            + (f" | Thrombolysis ({ss.get('sel_ed_thromb_ind', '')}): {ss.get('txt_ed_thromb_agent', '') or 'given'}" if ss.get('chk_ed_thrombolysis') else "")
            + "\n\n"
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
            f"• Bedside Hemodynamics: HR {ss.get('num_hr_bpm', 90)} bpm, BP {ss.get('num_sbp_mmHg', 120)}/{ss.get('num_dbp_mmHg', 80)} mmHg (MAP {calc_map} mmHg, SI {calc_shock_index}), RR {ss.get('num_rr_min', 18)}/min, SpO2 {ss.get('num_spo2_pct', 98)}% (FiO2 {ss.get('num_fio2_pct', 21)}%, P/F {calc_pf_ratio}, ROX {calc_rox_index}, ROX-HR {calc_rox_hr_index}, ΔROX {calc_delta_rox:+.2f}), pH {ss.get('num_abg_ph', 7.40)}, CRT {ss.get('num_crt_sec', 2.0)}s, Lactate {ss.get('num_serum_lactate', 1.2)} mmol/L | DXT: {ss.get('txt_dxt', '') or 'NIL'}, Ketone: {ss.get('txt_ketone', '') or 'NIL'}, U/O: {ss.get('txt_uo', '') or 'NIL'}\n\n"

            f"{'POCUS Summary & Diagnostics:' + chr(10) + pocus_summary + chr(10) if pocus_summary else ''}"
            f"• Diagnostics: ECG: {ecg_findings if ecg_findings else 'Normal'} | CXR: {cxr_findings if cxr_findings else 'Clear'} | QSTAT: {ss.get('sel_qstat_test', 'Not Done / Nil')} | Trop I: {ss.get('txt_trop_i', '') or 'NIL'} | ProBNP: {ss.get('txt_pro_bnp', '') or 'NIL'} | Other Imagings: {other_ix if other_ix else 'NIL'}\n"
            f"• Renal Replacement Therapy (RRT): {dial_str}\n"
            + (f"• Procedures Done: {', '.join([lbl for ck, lbl in [('chk_proc_pleural','Pleural Tap/ICD'),('chk_proc_pericardio','Pericardiocentesis'),('chk_proc_ascitic','Paracentesis'),('chk_proc_lumbar','LP'),('chk_proc_bmat','BMAT'),('chk_proc_cvl','CVL'),('chk_proc_plex','PLEX')] if ss.get(ck, False)])}\n" if any(ss.get(ck, False) for ck in ['chk_proc_pleural','chk_proc_pericardio','chk_proc_ascitic','chk_proc_lumbar','chk_proc_bmat','chk_proc_cvl','chk_proc_plex']) else "")
            + (f"• Highest Inotrope Milestone: {ss.get('txt_high_ino_agents', '')} {ss.get('txt_high_ino_dosages', '')} | Duration: {ss.get('txt_high_ino_duration', '-')} | Indication: {ss.get('txt_high_ino_indication', '-')}\n" if (ss.get('txt_high_ino_agents', '').strip() or ss.get('txt_high_ino_dosages', '').strip()) else "")
            + "\n"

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
    if "1. AIM Discharge Summary" in sel_summary_format:
        _ds_ss = st.session_state
        _ds_adm_dt = _ds_ss.get("adm_date")
        _ds_dis_dt = _ds_ss.get("dis_date_export_tab") or _ds_ss.get("dis_date")
        _ds_adm_s = _ds_adm_dt.strftime("%d/%m/%Y") if _ds_adm_dt and hasattr(_ds_adm_dt, "strftime") else ""
        _ds_dis_s = _ds_dis_dt.strftime("%d/%m/%Y") if _ds_dis_dt and hasattr(_ds_dis_dt, "strftime") else ""

        _ds_hdr = [
            "ACUTE INTERNAL MEDICINE — DISCHARGE SUMMARY",
            "Hospital Bukit Mertajam",
            "--------------------------------------------------------------------------------",
        ]
        _h_r1 = [x for x in [
            f"Patient: {_ds_ss.get('patient_name').strip()}" if str(_ds_ss.get('patient_name', '') or '').strip() else "",
            f"Age/Sex: {_ds_ss.get('age_sex').strip()}" if str(_ds_ss.get('age_sex', '') or '').strip() else "",
        ] if x]
        _h_r2 = [x for x in [
            f"NRIC/Passport: {_ds_ss.get('ic_passport').strip()}" if str(_ds_ss.get('ic_passport', '') or '').strip() else "",
            f"RN/MRN: {_ds_ss.get('rn_mrn').strip()}" if str(_ds_ss.get('rn_mrn', '') or '').strip() else "",
        ] if x]
        _h_r3 = [x for x in [
            f"Admission: {_ds_adm_s}" if _ds_adm_s else "",
            f"Discharge: {_ds_dis_s}" if _ds_dis_s else "",
            f"Ward/Bed: {_ds_ss.get('ward_bed').strip()}" if str(_ds_ss.get('ward_bed', '') or '').strip() else "",
        ] if x]
        _h_r4 = [x for x in [
            f"AIM Physician: {str(_ds_ss.get('txt_vmo_name', '') or 'Dr. Carmen Koay Gaik Bee').strip()}",
            f"Team: {_ds_ss.get('txt_spec_in_charge').strip()}" if str(_ds_ss.get('txt_spec_in_charge', '') or '').strip() else "",
        ] if x]
        for _hr in (_h_r1, _h_r2, _h_r3, _h_r4):
            if _hr:
                _ds_hdr.append(" | ".join(_hr))

        _ds_secs = ["\n".join(_ds_hdr)]

        # 1. CONTINUOUS NUMBERED PROBLEM LIST (no duplicate elsewhere!)
        _raw_prob = str(_get_numbered_problem_list_text(_ds_ss) or "")
        _flat_probs = []
        for _pln in _raw_prob.splitlines():
            _ps = _pln.strip()
            if not _ps or _ps.lower() in ("primary diagnosis:", "secondary diagnosis:", "comorbidities:", "1. no diagnoses selected"):
                continue
            _ps = re.sub(r"^\d+\.\s*", "", _ps).strip()
            if _ps and _ps.lower() not in [x.lower() for x in _flat_probs]:
                _flat_probs.append(_ps)
        if _flat_probs:
            _ds_secs.append(
                "1. PROBLEM LIST\n" + "\n".join(f"{_pi}. {_pt}" for _pi, _pt in enumerate(_flat_probs, start=1))
            )

        # 2. BRIEF CLINICAL SUMMARY (concise — no full First RV dump, hide empty items)
        _brief_lines = []
        _hx_ds = str(_ds_ss.get("txt_history", "") or "").strip()
        if _hx_ds:
            _brief_lines.append(f"• Presentation: {_hx_ds}")
        _ed_procs = _ds_ss.get("mult_ed_procedures", []) or []
        if _ed_procs:
            _ed_p_s = ", ".join(_ed_procs)
            _ed_p_det = str(_ds_ss.get("txt_ed_proc_detail", "") or "").strip()
            if _ed_p_det:
                _ed_p_s += f" ({_ed_p_det})"
            _brief_lines.append(f"• ED Procedures: {_ed_p_s}")
        if _ds_ss.get("chk_ed_thrombolysis", False):
            _thr_t = str(_ds_ss.get("sel_ed_thrombolysis_ind", "") or "").strip()
            _thr_d = str(_ds_ss.get("txt_ed_thrombolysis_detail", "") or "").strip()
            _thr_s = ", ".join([x for x in [_thr_t, _thr_d] if x]) or "Given"
            _brief_lines.append(f"• ED Thrombolysis: {_thr_s}")
        if _ds_ss.get("sel_inotropes_needed", "No") == "Yes":
            _ino_s = str(_ds_ss.get("txt_ino_milestone", "") or _ds_ss.get("sel_ino_agent", "") or "Required").strip()
            _brief_lines.append(f"• Inotropes: {_ino_s}")
        if _ds_ss.get("sel_dialysis_needed", "No") == "Yes":
            _ds_rrt = str(dial_str if 'dial_str' in locals() else _ds_ss.get("sel_dialysis_mode", "Yes")).strip()
            if _ds_rrt:
                _brief_lines.append(f"• Renal Replacement Therapy (RRT): {_ds_rrt}")
        _proc_done_ds = []
        for _pk_ds, _pl_ds in [
            ("chk_proc_pleural", "Pleural Tap / ICD"),
            ("chk_proc_peri", "Pericardiocentesis"),
            ("chk_proc_ascites", "Paracentesis"),
            ("chk_proc_lp", "Lumbar Puncture"),
            ("chk_proc_bmat", "BMAT"),
            ("chk_proc_cvl", "CVL"),
            ("chk_proc_plex", "Plasma Exchange (PLEX)"),
        ]:
            if _ds_ss.get(_pk_ds):
                _proc_done_ds.append(_pl_ds)
        if _ds_ss.get("chk_proc_others"):
            _po_txt = str(_ds_ss.get("txt_proc_others", "") or "").strip()
            _proc_done_ds.append(f"Other ({_po_txt})" if _po_txt else "Other procedure")
        if _proc_done_ds:
            _brief_lines.append("• Procedures Done: " + ", ".join(_proc_done_ds))
        if _brief_lines:
            _ds_secs.append("2. CLINICAL SUMMARY & KEY INTERVENTIONS\n" + "\n".join(_brief_lines))

        # 3. KEY INVESTIGATIONS (only non-empty items)
        _ix_lines = []
        _latest_ix_ds = str(_get_latest_investigations_reviewed_summary(_ds_ss) or "").strip()
        if _latest_ix_ds and _latest_ix_ds.lower() not in ("nil", "none", "no investigations recorded"):
            _ix_lines.append(_latest_ix_ds)
        _cxr_ds = str(_ds_ss.get("txt_cxr", "") or "").strip()
        if _cxr_ds:
            _ix_lines.append(f"• CXR: {_cxr_ds}")
        _oth_rad_ds = str(_ds_ss.get("txt_other_rad", "") or "").strip()
        if _oth_rad_ds:
            _ix_lines.append(f"• Other Imaging: {_oth_rad_ds}")
        # On-Admission Hemodynamic & Oxygenation Table (clean single line, omit missing)
        _ds_sbp = float(_ds_ss.get("num_sbp_mmHg", 0) or 0)
        _ds_dbp = float(_ds_ss.get("num_dbp_mmHg", 0) or 0)
        _ds_hr = float(_ds_ss.get("num_hr_bpm", 0) or 0)
        _ds_pao2 = float(_ds_ss.get("num_pao2_mmHg", 0) or 0)
        _ds_paco2 = float(_ds_ss.get("num_paco2_mmHg", 0) or 0)
        _ds_fio2 = float(_ds_ss.get("num_fio2_pct", 0) or 0)
        _hm_parts = []
        if _ds_sbp > 0 and _ds_dbp > 0:
            _hm_parts.append(f"MAP {round((_ds_sbp + 2 * _ds_dbp) / 3.0, 1)}")
        if _ds_dbp > 0:
            _hm_parts.append(f"DBP {int(_ds_dbp)}")
        if _ds_hr > 0 and _ds_sbp > 0:
            _hm_parts.append(f"SI {round(_ds_hr / _ds_sbp, 2)}")
        if _ds_hr > 0 and _ds_dbp > 0:
            _hm_parts.append(f"DSI {round(_ds_hr / _ds_dbp, 2)}")
        if _ds_pao2 > 0 and _ds_fio2 > 0:
            _hm_parts.append(f"PFR {int(round(_ds_pao2 / (_ds_fio2 / 100.0)))}")
        if _ds_pao2 > 0 and _ds_fio2 > 0 and _ds_paco2 > 0:
            _hm_parts.append(f"A-a {int(round(((_ds_fio2 / 100.0) * 713.0) - (_ds_paco2 / 0.8) - _ds_pao2))}")
        if _hm_parts:
            _ix_lines.append("• On-Admission Hemodynamics: " + " | ".join(_hm_parts))

        # Serial / Repeated POCUS (excludes Overall Impression in Discharge Summary)
        _sp_rows = _ds_ss.get("serial_pocus_rows", []) or []
        for _spr in _sp_rows:
            if not isinstance(_spr, dict):
                continue
            _rv_lbl = str(_spr.get("Review / Date", "") or "").strip()
            _rv_sum = str(_spr.get("POCUS Summary", "") or "").strip()
            if _rv_sum:
                _ix_lines.append(f"• POCUS ({_rv_lbl or 'Review'}): {_rv_sum}")

        if _ix_lines:
            _ds_secs.append("3. KEY INVESTIGATIONS\n" + "\n".join(_ix_lines))

        # 4. TIDY CONTINUOUS MEDICATION LIST (no Group A/B/C clutter, no fake defaults)
        _ds_med_items = []
        _seen_meds = set()

        def _push_med(_entry):
            _e = re.sub(r"\s+", " ", str(_entry or "").strip())
            if _e and _e.lower() not in _seen_meds:
                _seen_meds.add(_e.lower())
                _ds_med_items.append(_e)

        for _m_obj in (_ds_ss.get("confirmed_discharge_meds", []) or []):
            if not isinstance(_m_obj, dict):
                continue
            _orig = str(_m_obj.get("original") or "").strip()
            _reg = str(_m_obj.get("regimen") or "").strip()
            _dec = str(_m_obj.get("decision") or "").strip()
            _rsn = str(_m_obj.get("reason") or "").strip()
            _dec_l = _dec.lower()
            if "discontinu" in _dec_l or "stop" in _dec_l:
                _label = f"{_orig} (discontinued)"
                if _rsn:
                    _label += f" — {_rsn}"
                _push_med(_label)
            elif "withhold" in _dec_l or "held" in _dec_l:
                _label = f"{_orig} (withheld)"
                if _rsn:
                    _label += f" — {_rsn}"
                _push_med(_label)
            elif "different" in _dec_l or "adjust" in _dec_l or "reduc" in _dec_l or "increas" in _dec_l:
                _verb = "increased" if "increas" in _dec_l else ("reduced" if "reduc" in _dec_l else "adjusted")
                if _reg and _orig and _reg.lower() != _orig.lower():
                    _label = f"{_reg} ({_verb} from {_orig})"
                else:
                    _label = _reg or _orig
                if _rsn:
                    _label += f" — {_rsn}"
                _push_med(_label)
            elif "restart" in _dec_l:
                _label = f"{_reg or _orig} (restarted)"
                if _orig and _reg and _reg.lower() != _orig.lower():
                    _label = f"{_reg} (restarted, prev {_orig})"
                _push_med(_label)
            elif "new" in _dec_l or not _orig:
                _push_med(_reg or _orig)
            else:
                _push_med(_reg or _orig)

        # Include discontinued / withheld meds from live_reconciliation if not already captured
        for _lr_obj in (_ds_ss.get("live_reconciliation", []) or []):
            if not isinstance(_lr_obj, dict):
                continue
            _l_name = str(_lr_obj.get("name") or _lr_obj.get("original") or "").strip()
            _l_stat = str(_lr_obj.get("status") or _lr_obj.get("action") or "").strip()
            _l_sl = _l_stat.lower()
            if not _l_name:
                continue
            if any(_x in _l_sl for _x in ("stop", "discontinu", "off")):
                if not any(_l_name.lower() in _ex.lower() for _ex in _ds_med_items):
                    _push_med(f"{_l_name} (discontinued)")
            elif any(_x in _l_sl for _x in ("withhold", "hold", "held")):
                if not any(_l_name.lower() in _ex.lower() for _ex in _ds_med_items):
                    _push_med(f"{_l_name} (withheld)")

        if _ds_med_items:
            _ds_secs.append(
                "4. DISCHARGE MEDICATIONS\n" + "\n".join(f"{_mi}. {_mt}" for _mi, _mt in enumerate(_ds_med_items, start=1))
            )

        # 5. TCA / FOLLOW-UP PLAN (only lines with input!)
        _tca_lines = []
        _kk_dt_ds = _ds_ss.get("dt_tca_kk")
        _kk_txt_ds = str(_ds_ss.get("txt_tca_kk", "") or "").strip()
        if _kk_dt_ds or _kk_txt_ds:
            _kk_s = _kk_txt_ds
            if _kk_dt_ds and hasattr(_kk_dt_ds, "strftime"):
                _kk_dt_s = _kk_dt_ds.strftime("%d/%m/%Y")
                _kk_s = f"{_kk_dt_s} ({_kk_s})" if _kk_s else _kk_dt_s
            _tca_lines.append(f"• TCA KK: {_kk_s}")

        _aim_plan_ds = str(_ds_ss.get("txt_aim_clinic_plan", "") or _ds_ss.get("txt_plan_dis_fup_export_tab", "") or "").strip()
        _ix1_list = list(_ds_ss.get("mult_plan_ix_1", []) or [])
        _ix1_dt = _ds_ss.get("dt_plan_ix_date_1")
        _ix1_dt_s = _ix1_dt.strftime("%d/%m/%Y") if _ix1_dt and hasattr(_ix1_dt, "strftime") else ""
        if _aim_plan_ds or _ix1_list or _ix1_dt_s:
            _aim_line = "• TCA AIM Clinic"
            if _aim_plan_ds:
                _aim_line += f": {_aim_plan_ds}"
            if _ix1_list:
                _aim_line += f", with {', '.join(_ix1_list)}"
            if _ix1_dt_s:
                _aim_line += f" appt on {_ix1_dt_s}"
            _tca_lines.append(_aim_line)

        _ix2_list = list(_ds_ss.get("mult_plan_ix_2", []) or [])
        _ix2_dt = _ds_ss.get("dt_plan_ix_date_2")
        if _ix2_list or _ix2_dt:
            _ix2_s = ", ".join(_ix2_list) if _ix2_list else "Repeat Labs"
            if _ix2_dt and hasattr(_ix2_dt, "strftime"):
                _ix2_s += f" on {_ix2_dt.strftime('%d/%m/%Y')}"
            _tca_lines.append(f"• Repeat Labs #2: {_ix2_s}")

        _sub_nm = str(_ds_ss.get("txt_tca_subspec_name", "") or "").strip()
        _sub_dt = _ds_ss.get("dt_tca_subspec")
        if _sub_nm or _sub_dt:
            _sub_s = _sub_nm or "Subspecialty Clinic"
            if _sub_dt and hasattr(_sub_dt, "strftime"):
                _sub_s += f" on {_sub_dt.strftime('%d/%m/%Y')}"
            _tca_lines.append(f"• TCA {_sub_s}")

        _img_nm = str(_ds_ss.get("txt_tca_imaging_type", "") or "").strip()
        _img_dt = _ds_ss.get("dt_tca_imaging")
        if _img_nm or _img_dt:
            _img_s = _img_nm or "Imaging"
            if _img_dt and hasattr(_img_dt, "strftime"):
                _img_s += f" on {_img_dt.strftime('%d/%m/%Y')}"
            _tca_lines.append(f"• Imaging Appt: {_img_s}")

        _int_nm = str(_ds_ss.get("txt_tca_intervention_type", "") or "").strip()
        _int_dt = _ds_ss.get("dt_tca_intervention")
        if _int_nm or _int_dt:
            _int_s = _int_nm or "Intervention"
            if _int_dt and hasattr(_int_dt, "strftime"):
                _int_s += f" on {_int_dt.strftime('%d/%m/%Y')}"
            _tca_lines.append(f"• Intervention Appt: {_int_s}")

        _spix_nm = str(_ds_ss.get("txt_tca_special_ix_type", "") or "").strip()
        _spix_dt = _ds_ss.get("dt_tca_special_ix")
        if _spix_nm or _spix_dt:
            _spix_s = _spix_nm or "Special Investigation"
            if _spix_dt and hasattr(_spix_dt, "strftime"):
                _spix_s += f" on {_spix_dt.strftime('%d/%m/%Y')}"
            _tca_lines.append(f"• Special Ix Appt: {_spix_s}")

        if _tca_lines:
            _ds_secs.append("5. TCA & FOLLOW-UP PLAN\n" + "\n".join(_tca_lines))

        summary_text = "\n\n".join(_ds_secs)

    if "7. Referral Letter to Klinik Kesihatan" in sel_summary_format:
        _kk_target = str(st.session_state.get("txt_kk_name", "Klinik Kesihatan") or "Klinik Kesihatan").strip()
        _kk_cases = list(st.session_state.get("mult_kk_templates", []) or [])
        _kk_extra = str(st.session_state.get("txt_kk_extra_plan", "") or "").strip()
        _kk_dis_dt = st.session_state.get("dis_date_export_tab") or st.session_state.get("dis_date")
        _kk_dis_s = _kk_dis_dt.strftime("%d/%m/%Y") if _kk_dis_dt and hasattr(_kk_dis_dt, "strftime") else "TBC"
        _kk_adm_dt = st.session_state.get("adm_date")
        _kk_adm_s = _kk_adm_dt.strftime("%d/%m/%Y") if _kk_adm_dt and hasattr(_kk_adm_dt, "strftime") else "NIL"
        _kk_prob = _get_numbered_problem_list_text(st.session_state)
        _kk_meds = _get_confirmed_discharge_meds_summary(st.session_state)
        if isinstance(_kk_meds, tuple):
            _kk_meds = _kk_meds[0]
        _kk_meds_s = str(_kk_meds or "").strip() or "As per discharge prescription."

        _kk_plan_map = {
            "CKD Stage 3 & below (stable RP, not keen for HD)": (
                "CKD Stage 3 & below (Stable Renal Profile, Not Keen for HD)",
                "Stable renal profile on discharge; patient/family not keen for renal replacement therapy/HD. "
                "Please continue regular BP & glycemic control, avoid nephrotoxins (NSAIDs/unsupervised traditional meds), "
                "and monitor serial renal profile & electrolytes (Urea/Creat/K+/HCO3) as clinically indicated."
            ),
            "HFrEF (awaiting / post cardiac intervention, optimised HF at MOPD/AIM)": (
                "HFrEF (Optimised at AIM / MOPD)",
                "Heart failure optimised under AIM/MOPD care (awaiting or post cardiac intervention). "
                "Please continue GDMT, monitor volume status, daily weight, BP/HR, and serial renal profile/K+ "
                "after any medication titration. Please refer back to hospital if worsening dyspnoea, orthopnoea, "
                "or fluid overload develops."
            ),
            "HFpEF (no active cardiac intervention, for CV optimization)": (
                "HFpEF (CV Risk Optimization)",
                "No active cardiac intervention required. Please continue cardiovascular risk factor optimization "
                "(BP, glycaemia, lipids, weight management), diuretic titration as needed for congestion, "
                "and encourage low-salt diet and fluid awareness."
            ),
            "Recent viral pneumonia with respiratory failure (for symptom & comorbidity F/U)": (
                "Post Viral Pneumonia with Respiratory Failure",
                "Recently discharged from AIM after recovery from viral pneumonia with respiratory failure. "
                "Please follow up on residual respiratory symptoms, exercise tolerance, SpO2 if symptomatic, "
                "and continue optimization of background comorbidities. Refer back if worsening SOB, fever, or hypoxia."
            ),
            "DM / HTN / Dyslipidemia (stable, no active issues)": (
                "Stable DM / HTN / Dyslipidemia",
                "No active inpatient issues. Please continue routine chronic disease follow-up, medication supply, "
                "HbA1c / lipid / BP / renal profile monitoring per primary care schedule, and lifestyle counselling."
            ),
            "Post poisoning / snake bite (for primary healthcare F/U)": (
                "Post Poisoning / Snake Bite Follow-Up",
                "Acute episode stabilized in hospital. Please review wound/symptom resolution, repeat bloods if indicated, "
                "and provide appropriate counselling/psychosocial support as needed."
            ),
        }

        _kk_care_lines = []
        for _kc in _kk_cases:
            if _kc in _kk_plan_map:
                _k_title, _k_body = _kk_plan_map[_kc]
                _kk_care_lines.append(f"• {_k_title}: {_k_body}")
        if _kk_extra:
            _kk_care_lines.append(f"• Additional Plan: {_kk_extra}")
        _kk_care_block = "\n".join(_kk_care_lines) if _kk_care_lines else "• Continuation of primary care follow-up, medication supply, and monitoring of comorbidities."

        summary_text = (
            f"REFERRAL LETTER — CONTINUATION OF CARE\n"
            f"To: Pegawai Perubatan, {_kk_target}\n"
            f"From: Acute Internal Medicine (AIM), Hospital Bukit Mertajam\n"
            f"Date: {_kk_dis_s}\n"
            f"--------------------------------------------------------------------------------\n"
            f"Patient Name : {st.session_state.get('patient_name') or 'NIL'}\n"
            f"NRIC/Passport: {st.session_state.get('ic_passport') or 'NIL'}   |   RN/MRN: {st.session_state.get('rn_mrn') or 'NIL'}\n"
            f"Age / Gender : {st.session_state.get('age_sex') or 'NIL'}   |   Contact: {st.session_state.get('contact_num') or 'NIL'}\n"
            f"Admission    : {_kk_adm_s}   |   Discharge: {_kk_dis_s}\n"
            f"AIM Physician: {st.session_state.get('txt_vmo_name') or 'Dr. Carmen Koay Gaik Bee'}\n"
            f"--------------------------------------------------------------------------------\n\n"
            f"Dear Doctor,\n\n"
            f"Thank you for seeing this patient for continuation of care following recent AIM admission.\n\n"
            f"1. DIAGNOSES & COMORBIDITIES\n"
            f"{_kk_prob}\n\n"
            f"2. CONTINUATION-OF-CARE PLAN AT {_kk_target.upper()}\n"
            f"{_kk_care_block}\n\n"
            f"3. DISCHARGE MEDICATIONS\n"
            f"{_kk_meds_s}\n\n"
            f"4. REFER-BACK / RED-FLAG CRITERIA\n"
            f"• Worsening shortness of breath, chest pain, syncope, or hypoxia (SpO2 <92%)\n"
            f"• Rapid fluid overload, reduced urine output, or acute renal deterioration / severe electrolyte derangement\n"
            f"• Persistent fever, haemodynamic instability, or acute clinical deterioration\n\n"
            f"Thank you for your kind co-operation and ongoing care.\n\n"
            f"Yours sincerely,\n"
            f"{st.session_state.get('txt_mo_in_charge') or st.session_state.get('txt_spec_in_charge') or 'Acute Internal Medicine Team'}\n"
            f"Hospital Bukit Mertajam"
        )

    st.subheader("Generated Summary Preview & 1-Click Copy")
    st.session_state["txt_summary_preview"] = summary_text
    try:
        import json as _json_cp
        import streamlit.components.v1 as _components_cp
        _escaped_sum = _json_cp.dumps(str(summary_text or ""))
        _copy_html = (
            "<div style='margin:6px 0 10px 0;'>"
            "<button id='btn_copy_live_sum' style='width:100%;padding:12px 16px;font-size:16px;font-weight:700;"
            "background:#0f766e;color:#ffffff;border:none;border-radius:10px;cursor:pointer;'>"
            "📋 Copy Live Summary</button>"
            "</div>"
            "<script>"
            "const _txt = " + _escaped_sum + ";"
            "const _btn = document.getElementById('btn_copy_live_sum');"
            "_btn.addEventListener('click', async () => {"
            "  let ok = false;"
            "  try { if (navigator.clipboard && navigator.clipboard.writeText) { await navigator.clipboard.writeText(_txt); ok = true; } } catch(e) {}"
            "  if (!ok) {"
            "    try { const ta = document.createElement('textarea'); ta.value = _txt; ta.style.position='fixed'; ta.style.opacity='0';"
            "    document.body.appendChild(ta); ta.focus(); ta.select(); ok = document.execCommand('copy'); document.body.removeChild(ta); } catch(e) {}"
            "  }"
            "  _btn.textContent = ok ? '✅ Copied Live Summary!' : '⚠️ Long-press box below to copy';"
            "  _btn.style.background = ok ? '#15803d' : '#b45309';"
            "  setTimeout(() => { _btn.textContent = '📋 Copy Live Summary'; _btn.style.background = '#0f766e'; }, 2200);"
            "});"
            "</script>"
        )
        _components_cp.html(_copy_html, height=62)
    except Exception:
        pass
    st.caption("⚡ Or tap the copy icon at top-right of the box below:")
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
            loc_val = ss.get('sel_gcs_loc', 'Nil / Not Applicable')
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
            p2.add_run(f"SpO2: {st.session_state.get('num_spo2_pct', 0)}% (FiO2: {st.session_state.get('num_fio2_pct', 21)}%, P/F: {calc_pf_ratio}, ROX: {calc_rox_index}, ROX-HR: {calc_rox_hr_index}, ΔROX: {calc_delta_rox:+.2f})\n")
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
            loc_val = ss.get('sel_gcs_loc', 'Nil / Not Applicable')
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
                f"• RR: {st.session_state.get('num_rr_min', 0)}/min ({resp_p}) | SpO2: {st.session_state.get('num_spo2_pct', 0)}% (FiO2: {st.session_state.get('num_fio2_pct', 21)}%, P/F: {calc_pf_ratio}, ROX: {calc_rox_index}, ROX-HR: {calc_rox_hr_index}, ΔROX: {calc_delta_rox:+.2f})<br/>"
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

# Floating Scroll-to-Top button (iPhone Safari + Streamlit Cloud reliable)
try:
    import streamlit.components.v1 as _components_top
    _components_top.html(
        """
        <script>
        (function() {
            const pDoc = window.parent.document;
            const old = pDoc.getElementById('aim-scroll-top-btn');
            if (old) old.remove();
            const btn = pDoc.createElement('button');
            btn.id = 'aim-scroll-top-btn';
            btn.type = 'button';
            btn.innerHTML = '&#8593; Top';
            btn.setAttribute('aria-label', 'Scroll to top');
            btn.style.cssText = [
                'position: fixed',
                'right: 12px',
                'bottom: 112px',
                'z-index: 999999',
                'padding: 8px 12px',
                'border-radius: 999px',
                'border: none',
                'background: #0f766e',
                'color: #ffffff',
                'font-size: 13px',
                'font-weight: 700',
                'box-shadow: 0 4px 12px rgba(0,0,0,0.28)',
                'cursor: pointer',
                'opacity: 0.94',
                '-webkit-tap-highlight-color: transparent'
            ].join(';');
            function scrollAllTop() {
                try {
                    const known = [
                        pDoc.querySelector('[data-testid="stAppViewContainer"]'),
                        pDoc.querySelector('section[data-testid="stMain"]'),
                        pDoc.querySelector('section.main'),
                        pDoc.querySelector('.stMain'),
                        pDoc.querySelector('.main'),
                        pDoc.scrollingElement,
                        pDoc.documentElement,
                        pDoc.body
                    ];
                    known.forEach(function(el) {
                        if (!el) return;
                        try { el.scrollTop = 0; } catch(e) {}
                        try { if (el.scrollTo) el.scrollTo(0, 0); } catch(e) {}
                    });
                    // Catch any nested scrollable Streamlit container on iOS Safari
                    const all = pDoc.querySelectorAll('div, section, main');
                    for (let i = 0; i < all.length; i++) {
                        if (all[i].scrollTop > 0) {
                            try { all[i].scrollTop = 0; } catch(e) {}
                        }
                    }
                    try { window.parent.scrollTo(0, 0); } catch(e) {}
                    const h1 = pDoc.querySelector('h1, [data-testid="stAppViewBlockContainer"]');
                    if (h1 && h1.scrollIntoView) {
                        h1.scrollIntoView({ behavior: 'smooth', block: 'start' });
                    }
                } catch(e) {}
            }
            btn.addEventListener('click', scrollAllTop);
            btn.addEventListener('touchend', function(ev) { ev.preventDefault(); scrollAllTop(); }, { passive: false });
            pDoc.body.appendChild(btn);
        })();
        </script>
        """,
        height=0,
        width=0
    )
except Exception:
    pass
