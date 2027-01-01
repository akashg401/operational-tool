"""Universal intake UI used both from navigation and the workflow assistant."""
from pathlib import Path
import hashlib
import pandas as pd
import streamlit as st
from modules.universal_intake import collect_intake, validate_intake, export_dolphin_template, export_global_csv

ROOT=Path(__file__).resolve().parents[1]
TEMPLATE=ROOT/'assets'/'dolphin-template.xlsx'


def _csv_bytes(df):
    # Error/QC exports should not execute user-supplied formula strings in Excel.
    def safe(v):
        if isinstance(v,str) and v.lstrip().startswith(('=','+','-','@','\t','\r')):
            return "'"+v
        return v
    return df.apply(lambda c:c.map(safe)).to_csv(index=False).encode('utf-8-sig')


def render_intake(prefix='intake', portal_default='Dolphin portal', embedded=False):
    if not embedded:
        st.header('Universal Passenger Intake')
        st.caption('Combine files and pasted passenger details; review exceptions before exporting.')
    st.markdown('#### 1 · Upload passenger details')
    files=st.file_uploader('Excel, Word, PDF, passport images, CSV or text files',type=['xlsx','xls','docx','pdf','csv','tsv','txt','md','jpg','jpeg','png','webp','tif','tiff','bmp'],accept_multiple_files=True,key=f'{prefix}_files',help='Upload multiple files together. Reads supported worksheets, Word forms, PDF tables, fillable PDF form fields and labeled text. Scanned PDFs need OCR and may require extra review.')
    st.caption('Combine PDF, XLS/XLSX, DOCX and passport image files in the same batch. Passport details and address pages match by exact passport number. For PDFs, split files larger than 60 pages or 8 scanned pages. Always check PDF/OCR results against the original document.')
    pasted=st.text_area('Or paste an email, table or passenger form',height=145,key=f'{prefix}_pasted',placeholder='Paste passenger data here. Use a header row or clearly labeled fields.')
    st.markdown('#### 2 · Configure output')
    portal=st.radio('Portal', ['Dolphin portal','Global portal'],index=0 if portal_default.startswith('Dolphin') else 1,horizontal=True,key=f'{prefix}_portal')
    include_source_sheet=st.checkbox(
        'Include source sheet name in downloaded file',
        value=False,key=f'{prefix}_include_source_sheet',
        help='Adds a reference-only SOURCE SHEET NAME column at the end. Leave unchecked for the exact standard portal format.',
    )
    with st.expander('Common passenger details (optional)'):
        st.caption('Only fills missing values. Leave blank if not explicitly provided.')
        col1,col2=st.columns(2)
        start=col1.date_input('Travel start date',value=None,format='DD/MM/YYYY',key=f'{prefix}_start')
        end=col2.date_input('Travel end date',value=None,format='DD/MM/YYYY',key=f'{prefix}_end')
        cr=st.text_input('CR reference',key=f'{prefix}_cr')
        address=st.text_area('Common address',key=f'{prefix}_address')
    digest=(tuple((f.name,hashlib.sha256(f.getvalue()).hexdigest()) for f in files),hashlib.sha256(pasted.encode()).hexdigest(),portal,str(start),str(end),cr,address)
    col1,col2=st.columns([3,1]);process=col1.button('Process & validate',type='primary',key=f'{prefix}_process',disabled=not(files or pasted.strip()));reset=col2.button('Clear results',key=f'{prefix}_clear')
    result_key=f'{prefix}_result'; editor_key=f'{prefix}_editable'
    if reset:
        st.session_state.pop(result_key,None);st.session_state.pop(editor_key,None);st.rerun()
    if process:
        if start and end and end<start:
            st.error('End date cannot come before start date.');return
        defaults={k:v for k,v in {'start_date':start.strftime('%d/%m/%Y') if start else '', 'end_date':end.strftime('%d/%m/%Y') if end else '', 'cr_reference':cr,'address_line_1':address}.items() if v}
        try:
            with st.spinner('Reading files, extracting PDF text or scans, and checking records…'):
                records,issues=collect_intake([(f.name,f.getvalue()) for f in files],pasted_text=pasted,defaults=defaults,pin_master_path=ROOT/'pin_master.xlsx')
            st.session_state.pop(editor_key,None)
            st.session_state[result_key]={'records':records,'issues':issues,'portal':portal,'digest':digest}
        except Exception as exc:
            st.error(f'Unable to process these files: {type(exc).__name__}. Check formats or try one source at a time.');return
    result=st.session_state.get(result_key)
    if result is None: return
    if result['digest'] != digest:
        st.info('Inputs changed. Process & validate again before exporting.');return
    st.markdown('#### 3 · Review & validate')
    records=result['records']; original_issues=result['issues']
    if records.empty:
        st.warning('No passenger records were identified. Review the source issues and adjust the input.')
        if not original_issues.empty: st.dataframe(original_issues,use_container_width=True,hide_index=True)
        return
    st.caption('Editable results. Remove conflicting duplicate rows only after comparing sources. Source columns remain available for review. The source sheet name is included in the download only when selected above.')
    provenance=[c for c in records.columns if c.startswith('source_')]
    edited=st.data_editor(records,use_container_width=True,hide_index=True,key=editor_key,disabled=provenance,num_rows='dynamic')
    try:
        current=validate_intake(edited)
    except Exception as exc:
        st.error(f'Validation could not run: {type(exc).__name__}');return
    source_issues=original_issues[original_issues['row_index'].isna()] if 'row_index' in original_issues else original_issues
    cols=st.columns(3);cols[0].metric('Passenger rows',len(edited));cols[1].metric('Current validation issues',len(current));cols[2].metric('Source notices',len(source_issues))
    if not current.empty:
        st.warning('Resolve critical errors before using the file for issuance. The draft can still be exported for correction.')
        st.dataframe(current,use_container_width=True,hide_index=True)
    elif not source_issues.empty:
        st.info('No current validation errors detected; review unresolved source notices before using the draft.')
    else: st.success('No current validation issues detected. Review the result before use.')
    if not original_issues.empty:
        with st.expander('Original source and validation notices'):
            st.dataframe(original_issues,use_container_width=True,hide_index=True)
            st.download_button('Download initial notices',_csv_bytes(original_issues),'intake_initial_notices.csv','text/csv',key=f'{prefix}_initial_csv')
    st.markdown('#### 4 · Export')
    if result['portal']!=portal:
        st.info('Portal selection changed. Process again to regenerate a matching output.');return
    if not current.empty:
        st.download_button('Download current error report',_csv_bytes(current),'intake_validation.csv','text/csv',key=f'{prefix}_validation_csv')
    try:
        if portal.startswith('Dolphin'):
            data=export_dolphin_template(edited,TEMPLATE,include_source_sheet=include_source_sheet)
            st.download_button('Download Dolphin XLSX draft' if not current.empty or not source_issues.empty else 'Download Dolphin XLSX',data,'Dolphin_Group_Policy.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',type='primary',key=f'{prefix}_dolphin')
        else:
            data=export_global_csv(edited,include_source_sheet=include_source_sheet)
            st.download_button('Download Global CSV draft' if not current.empty or not source_issues.empty else 'Download Global CSV',data,'Global_Portal.csv','text/csv',type='primary',key=f'{prefix}_global')
    except Exception as exc:
        st.error(f'Export failed: {type(exc).__name__}. Review the data and try again.')
