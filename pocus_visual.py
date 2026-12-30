"""Clickable LUS and IVC/VExUS controls for App_12v3. Visuals generated with Microsoft Copilot."""
from pathlib import Path
from PIL import Image
import streamlit as st
from streamlit_image_coordinates import streamlit_image_coordinates

BASE = Path(__file__).resolve().parent
NAMES = ['Upper anterior', 'Lower anterior', 'Upper lateral', 'Lower lateral', 'Upper posterior', 'Lower posterior']

def _map_click(x, y, posterior=False):
    # Images are displayed at 768 x 512 (half of their 1536 x 1024 source size).
    # Hit boxes are deliberately confined to central label areas to avoid ambiguous borders.
    if posterior:
        points = {'L5':(260,180), 'L6':(245,365), 'R5':(500,180), 'R6':(505,365)}
    else:
        points = {'R1':(270,130), 'R2':(265,330), 'R3':(140,240), 'R4':(115,395),
                  'L1':(500,130), 'L2':(490,330), 'L3':(625,240), 'L4':(655,395)}
    candidates = [(abs(x-a)**2 + abs(y-b)**2, name) for name,(a,b) in points.items()]
    distance, zone = min(candidates)
    return zone if distance < 85**2 else None

def render_lus():
    st.markdown('#### 1. Lung POCUS | Interactive aeration score')
    status = st.selectbox('Lung POCUS Assessment Status', ['Not Done','Done'], key='sel_pocus_lung_status')
    if status != 'Done':
        return
    mode = st.radio('Lung POCUS Assessment Mode', ['12-Zone Assessment (Score /36)','Anterior 8-Zone Assessment (/24)'], key='rad_lung_mode', horizontal=True)
    count = 4 if '8-Zone' in mode else 6
    st.caption('Click the labelled zone on the lung illustration, then choose its score. Posterior view appears only in 12-zone mode.')
    img_front = Image.open(BASE / 'lus_front.png')
    value = streamlit_image_coordinates(img_front, width=768, key='lus_front_click', cursor='pointer')
    if value:
        stamp = ('front',value.get('unix_time'),value.get('x'),value.get('y'))
        if st.session_state.get('lus_last_click') != stamp:
            zone = _map_click(value['x'],value['y'])
            if zone:
                st.session_state['lus_active_zone'] = zone
            st.session_state['lus_last_click'] = stamp
    if count == 6:
        st.caption('Posterior view')
        img_back = Image.open(BASE / 'lus_posterior.png')
        value = streamlit_image_coordinates(img_back, width=768, key='lus_back_click', cursor='pointer')
        if value:
            stamp = ('back',value.get('unix_time'),value.get('x'),value.get('y'))
            if st.session_state.get('lus_last_click') != stamp:
                zone = _map_click(value['x'],value['y'],True)
                if zone:
                    st.session_state['lus_active_zone'] = zone
                st.session_state['lus_last_click'] = stamp
    active = st.session_state.get('lus_active_zone','R1')
    if int(active[1:]) > count:
        active = 'R1'
        st.session_state['lus_active_zone'] = active
    st.markdown(f'**Selected: {active} · {NAMES[int(active[1:])-1]}**')
    choices = st.columns(5)
    for score in range(4):
        if choices[score].button(f'{score}',key=f'lus_score_{score}',use_container_width=True):
            st.session_state[f'lus_zone_{active}'] = score
            st.rerun()
    if choices[4].button('Clear',key='lus_clear',use_container_width=True):
        st.session_state.pop(f'lus_zone_{active}',None)
        st.rerun()
    st.caption('0 Normal A-lines | 1 Separated B-lines | 2 Coalescent B-lines | 3 Consolidation')
    rows=[]; values=[]
    for i in range(1,count+1):
        row={'Zone':NAMES[i-1]}
        for side in ['R','L']:
            v=st.session_state.get(f'lus_zone_{side}{i}')
            row['Right' if side=='R' else 'Left']='Not assessed' if v is None else v
            if v is not None:values.append(v)
        rows.append(row)
    st.dataframe(rows,hide_index=True,use_container_width=True)
    total=sum(values);max_score=count*6
    st.session_state['num_lus_score']=total
    st.metric('LUS score',f'{total}/{max_score}',f'{len(values)}/{count*2} zones scored',delta_color='off')
    if len(values)<count*2:
        st.warning('Incomplete: score is provisional; unassessed zones are not zero.')
    st.text_area('Lung POCUS Zone Findings & Details',key='txt_pocus_lung')

def render_vexus():
    st.markdown('#### 2. Vascular POCUS | IVC and VExUS')
    status=st.selectbox('Vascular / IVC POCUS Status',['Not Done','Done'],key='sel_pocus_vessels_status')
    if status!='Done':return
    ivc=st.number_input('IVC Diameter (cm)',min_value=0.0,max_value=5.0,value=0.0,step=0.1,key='num_ivc_diam')
    st.selectbox('IVC Collapsibility',['Not Examined','Collapsible >50%','Collapsible <50%','Distended'],key='sel_ivc_coll')
    st.caption('Select the Doppler pattern for each vessel. Normal / Mild / Severe buttons are clickable.')
    descriptions={
      'Hepatic':('S > D','S < D, antegrade','S reversal'),
      'Portal':('Pulsatility <30%','Pulsatility 30–<50%','Pulsatility ≥50%'),
      'Intrarenal':('Continuous','Discontinuous biphasic','Discontinuous monophasic (D only)')}
    chosen={}
    for vessel,descs in descriptions.items():
        st.markdown(f'**{vessel} vein Doppler**')
        cols=st.columns(4)
        for i,label in enumerate(['Not assessed','Normal','Mild','Severe']):
            if cols[i].button(label,key=f'vex_{vessel}_{i}',use_container_width=True):
                st.session_state[f'vex_pattern_{vessel}']=i-1
                st.rerun()
        selected=st.session_state.get(f'vex_pattern_{vessel}',-1)
        chosen[vessel]=selected
        st.caption('Selected: '+('Not assessed' if selected<0 else ['Normal','Mild','Severe'][selected]+' · '+descs[selected]))
    if ivc==0:
        grade=None
    elif ivc<2:
        grade=0
    elif all(x>=0 for x in chosen.values()):
        grade=min(3,1+sum(x==2 for x in chosen.values()))
    else:
        grade=None
    labels=['None / Grade 0','Mild Venous Congestion (Grade 1)','Moderate Venous Congestion (Grade 2)','Severe Venous Congestion (Grade 3)']
    if grade is None:
        st.session_state['sel_vexus_grade']='Not Done'
        st.warning('VExUS incomplete. No grade assigned.')
    else:
        st.session_state['sel_vexus_grade']=labels[grade]
        st.success(f'VExUS Grade {grade}')
    st.caption('Conventional IVC-gated VExUS. Grade 0: IVC <2 cm; with IVC ≥2 cm, grade 1: zero severe patterns, grade 2: one, grade 3: two or more. Interpret clinically.')
