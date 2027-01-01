"""Chat-native operations assistant: one message composer, all files in chat."""
import re

import pandas as pd
import streamlit as st
from modules.assistant_dialog import new_task,advance



_FIELD_LABELS = {
    'dob': 'Date of Birth',
    'full_name': 'Passenger Name',
    'start_date': 'Travel Start Date',
    'end_date': 'Travel End Date',
    'passport_number': 'Passport Number',
    'mobile_number': 'Mobile Number',
    'pincode': 'PIN Code',
    'email': 'Email Address',
    'nominee_relation': 'Nominee Relationship',
    'cr_reference': 'CR Reference Number',
    'address_line_1': 'Address',
    'address_line_2': 'Address 2',
    'ifsc_code': 'IFSC Code',
    'input': 'Input',
    'duplicate': 'Duplicate Check',
    'unmapped': 'Unmapped Field',
}


def _issue_text(value):
    """Normalize missing display values without exposing record values."""
    if value is None or pd.isna(value):
        return ''
    return str(value).strip()


def _markdown_text(value):
    # Filenames and source labels are not markdown. Escape formatting/link
    # syntax so an attached file cannot introduce unwanted markup into chat.
    return re.sub(r'([\\`*_{}\[\]()#+.!<>|~-])', lambda match: chr(92) + match.group(0), str(value))


def issue_display_rows(issues):
    """Only display issue reason, field and provenance, never passenger data."""
    result = {'error': [], 'warning': [], 'info': [], 'processing': []}
    if issues is None or not hasattr(issues, 'empty') or issues.empty:
        return result
    for row in issues.to_dict('records'):
        severity = _issue_text(row.get('severity')).lower()
        if severity not in ('error', 'warning', 'info'):
            severity = 'processing'
        reason = _issue_text(row.get('issue')) or _issue_text(row.get('reason')) or 'Review source.'
        field = _issue_text(row.get('field'))
        field = _FIELD_LABELS.get(field, field.replace('_', ' ').title()) or 'Source'
        output_row = _issue_text(row.get('row_index'))
        try:
            n = float(output_row)
            passenger = int(n) if n.is_integer() and n > 0 else None
        except (ValueError, OverflowError):
            passenger = None
        location = f'Passenger {passenger} · output row {passenger + 1}' if passenger is not None else ''
        parts = []
        for key in ('source_file', 'source_sheet_name'):
            value = _issue_text(row.get(key))
            if value and value not in parts:
                parts.append(value)
        source_row = _issue_text(row.get('source_row'))
        if source_row:
            parts.append(f'Source row/line {source_row}')
        result[severity].append({
            'Row': location,
            'Field': field,
            'Issue': reason,
            'Source': ' · '.join(parts),
        })
    return result


def _draw_issue_rows(rows):
    if len(rows) <= 12:
        for row in rows:
            title = ' · '.join(part for part in (row['Row'], row['Field']) if part)
            st.markdown(f"- **{_markdown_text(title)}:** {_markdown_text(row['Issue'])}")
            if row['Source']:
                st.caption(f"Source: {_markdown_text(row['Source'])}")
    else:
        # Every issue remains visible in the chat response. For big batches,
        # use a directly visible, scrollable table instead of hundreds of
        # individually rendered elements.
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
        st.caption('Scroll the issue table to review every entry.')


def _draw_issues(message):
    issue_frames = [message.get('issues'), message.get('additional_issues')]
    grouped = {'error': [], 'warning': [], 'info': [], 'processing': []}
    for frame in issue_frames:
        for category, rows in issue_display_rows(frame).items():
            grouped[category].extend(rows)
    for category, label, notice in (
        ('error', 'Errors', st.error),
        ('warning', 'Warnings', st.warning),
        ('processing', 'Processing issues', st.warning),
    ):
        rows = grouped[category]
        if rows:
            notice(f'{label} ({len(rows)}) — review before using the output.')
            _draw_issue_rows(rows)
    info = grouped['info']
    if info:
        with st.expander(f'Information and automatic defaults ({len(info)})', expanded=False):
            st.caption('These notices are separate from errors and warnings.')
            _draw_issue_rows(info)

def _draw(message,index):
    role=message['role']
    with st.chat_message(role, avatar='🧰' if role=='assistant' else None):
        if role=='user':
            if message.get('text'):st.markdown(message['text'] if len(message['text'])<2000 else message['text'][:2000]+'\n\n[Long pasted data retained for processing.]')
            for name in message.get('attachments',[]):st.caption('📎 '+name)
            return
        st.markdown(message.get('message',''))
        _draw_issues(message)
        preview=message.get('preview')
        if preview is not None and hasattr(preview,'empty') and not preview.empty:
            with st.expander('Review output preview',expanded=False):st.dataframe(preview.head(40),use_container_width=True,hide_index=True)
        for i,out in enumerate(message.get('outputs',[])):
            st.download_button('⬇ Download '+out['name'],out['data'],out['name'],out['mime'],key=f'assistant_result_{index}_{i}',on_click='ignore')


def quick_choices(state, history):
    """Only the current question gets clickable options; typed chat is unchanged."""
    waiting=state.get('awaiting')
    if waiting=='command' or not history:
        return [
            ('Passenger intake','format passenger data'),
            ('Passport copies','extract passport copies to portal format'),
            ('Merge policy reports','merge policy reports'),
            ('Download policies','download policy PDFs'),
            ('Split PDFs','split PDF'),
            ('Merge PDFs','merge PDF files'),
        ]
    if waiting=='portal':
        return [('Dolphin XLSX','Dolphin'),('Global CSV','Global')]
    if waiting=='hub_wise':
        return [('Hub-wise','hub-wise'),('One folder','flat')]
    if waiting=='chain_download':
        return [('Download merged Excel','download merged workbook'),('Download policy PDFs','download policy PDFs')]
    if waiting=='chain_partial':
        return [('Continue with merged report','continue with merged report'),('New task','new task')]
    if waiting=='chain_retry':
        return [('Retry','retry'),('New task','new task')]
    if waiting=='confirm_route':
        return [('Yes, confirm','yes'),('No, choose another','no')]
    if waiting=='split_mode':
        return [('3 pages','3 pages'),('4 pages','4 pages'),
                ('Detect policy cards','detect by TRAVEL PROTECTION CARD'),
                ('Invoice trigger','split invoices')]
    if waiting=='trigger':
        return [('Tax Invoice','Tax Invoice')]
    if state.get('completed') and state.get('route')=='intake':
        source_choice = ('Exclude source sheet name','exclude source sheet name') if state.get('options',{}).get('include_source_sheet') else ('Include source sheet name','include source sheet name')
        return [('Add more passengers','add more passengers'),('Download current batch','download current batch'),('New batch','new batch'),source_choice]
    return []


def _choice_buttons(state,history):
    choices=quick_choices(state,history)
    if not choices:return None
    st.caption('Choose an option or type your own reply.')
    cols=st.columns(min(len(choices),3))
    selected=None
    for i,(label,command) in enumerate(choices):
        with cols[i%len(cols)]:
            if st.button(label,key=f'ag_choice_{len(history)}_{i}',use_container_width=True):
                selected=command
    return selected


def render_assistant():
    st.header('AG · AI Assistant')
    st.caption('Chat, attach files, paste passenger data, and get results directly here — no separate tool screens.')
    if 'operations_chat_task' not in st.session_state:st.session_state['operations_chat_task']=new_task()
    if 'operations_chat_history' not in st.session_state:st.session_state['operations_chat_history']=[]
    state=st.session_state['operations_chat_task'];history=st.session_state['operations_chat_history']
    if state.get('route')=='intake' and state.get('records') is not None:
        st.info(f'Current passenger batch: {len(state["records"])} records · add files or paste details to continue, or start a new batch.')
    left,right=st.columns([4,1])
    with left:
        status_slot=st.empty()
        try:
            from modules.assistant_local_llm import model_status
            status_slot.caption(f'Open-source local model: {model_status()} · ₹0 API cost')
        except Exception:status_slot.caption('Free local workflow engine · ₹0 API cost')
    with right:
        if st.button('Clear chat',key='assistant_clear_chat'):
            st.session_state['operations_chat_task']=new_task();st.session_state['operations_chat_history']=[];st.rerun()
    if not history:
        with st.chat_message('assistant',avatar='🧰'):
            st.markdown('Hi, I’m **AG**, your operations assistant. What can I do for you? Attach multiple PDF/Excel/Word files or passport photos with the paperclip or paste data directly. For example:\n\n- Convert these PDFs to Dolphin portal Excel.\n- Extract passport copies to Dolphin portal Excel; match detail and address pages by passport number.\n- Merge these reports.\n- Download these policies hub-wise.\n- Split this policy PDF every 4 pages.\n- Merge these PDFs in upload order.')
    for i,message in enumerate(history):_draw(message,i)
    selected=_choice_buttons(state,history)
    value=st.chat_input('Type a command or paste data; attach files here',key='assistant_request',accept_file='multiple',file_type=['pdf','xlsx','xls','docx','csv','tsv','txt','md','jpg','jpeg','png','webp','tif','tiff','bmp'])
    if selected is not None:text=selected;files=[]
    elif value is None:return
    elif isinstance(value,str):text=value;files=[]
    else:text=value.text or '';files=list(value.files or [])
    user={'role':'user','text':text,'attachments':[f.name for f in files]}
    history.append(user)
    # Attachment contents are held exclusively in the current user's session.
    with st.spinner('Working on your request…'):
        response=advance(state,text,[(f.name,f.getvalue()) for f in files])
    answer={'role':'assistant',**response};history.append(answer)
    st.rerun()
