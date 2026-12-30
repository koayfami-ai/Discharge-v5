"""Visual clickable VExUS module for insertion ONLY inside the existing IVC section."""
from pathlib import Path
from PIL import Image
import streamlit as st
from streamlit_image_coordinates import streamlit_image_coordinates

ASSETS = Path(__file__).resolve().parent
VESSELS = {
    'Hepatic': ['S > D', 'S < D, antegrade', 'S-wave reversal'],
    'Portal': ['Pulsatility <30%', 'Pulsatility 30–<50%', 'Pulsatility ≥50%'],
    'Intrarenal': ['Continuous', 'Discontinuous biphasic', 'Discontinuous monophasic (D only)'],
}
GRADE_LABELS = ['None / Grade 0', 'Mild Venous Congestion (Grade 1)',
                'Moderate Venous Congestion (Grade 2)', 'Severe Venous Congestion (Grade 3)']

def render_visual_vexus():
    """Call inside tab_w2, at the IVC / VExUS location, not inside Lung POCUS."""
    st.markdown('#### IVC / VExUS · Interactive Doppler assessment')
    status = st.selectbox('Vascular / IVC POCUS Status', ['Not Done', 'Done'], key='sel_pocus_vessels_status')
    if status != 'Done':
        return
    ivc = st.number_input('IVC Diameter (cm)', min_value=0.0, max_value=5.0, value=0.0,
                          step=0.1, key='num_ivc_diam')
    st.selectbox('IVC Collapsibility', ['Not Examined', 'Collapsible >50%',
                 'Collapsible <50%', 'Distended'], key='sel_ivc_coll')
    st.caption('Click the ultrasound image corresponding to each vessel pattern. The selected pattern is recorded below.')
    selections = {}
    for vessel, descriptions in VESSELS.items():
        st.markdown(f'**{vessel} vein Doppler**')
        columns = st.columns(3)
        for index, severity in enumerate(('normal', 'mild', 'severe')):
            with columns[index]:
                st.caption(f'{severity.title()} · {descriptions[index]}')
                img = Image.open(ASSETS / f'vexus_{vessel.lower()}_{severity}.png')
                result = streamlit_image_coordinates(img, width=220,
                            key=f'vexus_image_{vessel}_{severity}', cursor='pointer')
                if result:
                    stamp = (result.get('unix_time'), result.get('x'), result.get('y'))
                    stamp_key = f'vexus_last_click_{vessel}_{severity}'
                    if st.session_state.get(stamp_key) != stamp:
                        st.session_state[f'vexus_selected_{vessel}'] = index
                        st.session_state[stamp_key] = stamp
        chosen = st.session_state.get(f'vexus_selected_{vessel}')
        selections[vessel] = chosen
        st.info(f'{vessel}: ' + ('Not assessed' if chosen is None else
                               f'{["Normal", "Mild", "Severe"][chosen]} · {descriptions[chosen]}'))
        if st.button(f'Clear {vessel}', key=f'vexus_clear_{vessel}'):
            st.session_state.pop(f'vexus_selected_{vessel}', None)
            st.rerun()

    if ivc <= 0:
        grade = None
        reason = 'IVC diameter not recorded.'
    elif ivc < 2:
        grade = 0
        reason = 'IVC <2 cm.'
    elif any(v is None for v in selections.values()):
        grade = None
        reason = 'IVC ≥2 cm; one or more Doppler patterns not assessed.'
    else:
        severe = sum(v == 2 for v in selections.values())
        grade = min(3, 1 + severe)
        reason = f'IVC ≥2 cm; {severe} severely abnormal Doppler pattern(s).'
    st.session_state['sel_vexus_grade'] = GRADE_LABELS[grade] if grade is not None else 'Not Done'
    st.metric('Conventional VExUS grade', 'Incomplete' if grade is None else f'{grade}/3')
    st.caption(reason)
    st.caption('Conventional VExUS protocol; clinical interpretation required. Doppler reference crops are illustrative and should be reviewed for local use.')
