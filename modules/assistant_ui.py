"""Natural-language workflow assistant with a zero-cost local intent router."""
import io
import hashlib
import streamlit as st
from pypdf import PdfReader,PdfWriter
from modules.assistant_engine import ROUTES,route_request,suggested_portal,local_model_enabled


def render_assistant():
    st.header('AI Workflow Assistant')
    st.caption('Free workflow routing • no external AI API • does not issue policies')
    if local_model_enabled():
        st.info('Optional local Ollama language model enabled for ambiguous requests. Uploaded document contents are never sent to it.')
    else:
        st.info('The free cloud edition uses a local intent router, not a generative language model. It guides you through supported workflows and can produce files. Ask for one operation at a time.')
    st.markdown('**Try a request**')
    for col,route in zip(st.columns(len(ROUTES)),ROUTES):
        if col.button(route.title,key=f'assistant_example_{route.key}',use_container_width=True):
            st.session_state['assistant_route']=route.key
            st.session_state['assistant_notice']=f'Identified workflow: {route.title}.'
            st.session_state['assistant_prompt_value']=''
    instruction=st.chat_input('e.g. Convert these passenger forms to Dolphin portal format',key='assistant_request')
    if instruction:
        route,notice=route_request(instruction)
        st.session_state['assistant_route']=route.key if route else None
        st.session_state['assistant_prompt_value']=instruction
        st.session_state['assistant_notice']=notice
    notice=st.session_state.get('assistant_notice')
    if notice:
        if st.session_state.get('assistant_prompt_value'):
            with st.chat_message('user'):
                st.write(st.session_state['assistant_prompt_value'])
        with st.chat_message('assistant'):
            st.write(notice)
    route_key=st.session_state.get('assistant_route')
    route=next((r for r in ROUTES if r.key==route_key),None)
    if not route:
        st.caption('Supported: passenger intake, report merger, policy downloading, PDF splitting and PDF merging.');return
    st.markdown(f'### {route.title}')
    st.write(route.description)
    if route.key=='intake':
        from modules.intake_ui import render_intake
        render_intake(prefix='assistant_intake',portal_default=suggested_portal(st.session_state.get('assistant_prompt_value','')),embedded=True)
    elif route.key=='report_merger':
        from modules.policy_report_merger import merge_policy_reports,export_merged_report
        files=st.file_uploader('Upload the policy reports',type=['xlsx'],accept_multiple_files=True,key='assistant_reports')
        digest=tuple((f.name,hashlib.sha256(f.getvalue()).hexdigest()) for f in files)
        if st.button('Merge reports',type='primary',disabled=not files,key='assistant_merge_reports'):
            try:
                with st.spinner('Combining reports…'):
                    merged,summary=merge_policy_reports(files)
                    st.session_state['assistant_report_result']=(merged,summary,export_merged_report(merged),digest)
            except Exception as exc: st.error(f'Could not merge reports: {type(exc).__name__}')
        result=st.session_state.get('assistant_report_result')
        if result and result[3]==digest:
            merged,summary,output,_=result
            st.write(summary)
            st.dataframe(merged.head(20),use_container_width=True,hide_index=True)
            st.download_button('Download merged report',output,'Combined_Policy_Report.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key='assistant_reports_download')
    elif route.key=='merge':
        files=st.file_uploader('Upload PDF files in the desired order',type=['pdf'],accept_multiple_files=True,key='assistant_merge_pdfs')
        digest=tuple((f.name,hashlib.sha256(f.getvalue()).hexdigest()) for f in files)
        if st.button('Merge documents',type='primary',disabled=not files,key='assistant_pdf_merge'):
            try:
                writer=PdfWriter()
                for f in files:
                    reader=PdfReader(io.BytesIO(f.getvalue()))
                    for page in reader.pages: writer.add_page(page)
                buf=io.BytesIO();writer.write(buf)
                st.session_state['assistant_merged_pdf']=(buf.getvalue(),len(writer.pages),digest)
            except Exception as exc: st.error(f'Could not merge these PDF files: {type(exc).__name__}')
        result=st.session_state.get('assistant_merged_pdf')
        if result and result[2]==digest:
            st.success(f'Merged PDF has {result[1]} pages.')
            st.download_button('Download PDF',result[0],'merged.pdf','application/pdf',key='assistant_pdf_download')
    else:
        st.caption('Continue in the existing module to choose splitting rules or confirm the policy report and download options.')
        def go(): st.session_state['page']=route.key
        st.button(f'Open {route.title}',on_click=go,type='primary',key='assistant_open_route')
    if st.button('Start another task',key='assistant_reset'):
        for k in list(st.session_state):
            # Keep widget keys that are currently instantiated; clear result/state only.
            if k.startswith('assistant_') and (k.endswith('_result') or k in {'assistant_route','assistant_notice','assistant_prompt_value','assistant_merged_pdf'}):
                st.session_state.pop(k,None)
        st.rerun()
