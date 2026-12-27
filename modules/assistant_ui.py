"""Chat-native operations assistant: one message composer, all files in chat."""
import streamlit as st
from modules.assistant_dialog import new_task,advance


def _draw(message,index):
    role=message['role']
    with st.chat_message(role, avatar='🧰' if role=='assistant' else None):
        if role=='user':
            if message.get('text'):st.markdown(message['text'] if len(message['text'])<2000 else message['text'][:2000]+'\n\n[Long pasted data retained for processing.]')
            for name in message.get('attachments',[]):st.caption('📎 '+name)
            return
        st.markdown(message.get('message',''))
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
            ('Merge policy reports','merge policy reports'),
            ('Download policies','download policy PDFs'),
            ('Split PDFs','split PDF'),
            ('Merge PDFs','merge PDF files'),
        ]
    if waiting=='portal':
        return [('Dolphin XLSX','Dolphin'),('Global CSV','Global')]
    if waiting=='hub_wise':
        return [('Hub-wise','hub-wise'),('One folder','flat')]
    if waiting=='confirm_route':
        return [('Yes, confirm','yes'),('No, choose another','no')]
    if waiting=='split_mode':
        return [('3 pages','3 pages'),('4 pages','4 pages'),
                ('Detect policy cards','detect by TRAVEL PROTECTION CARD'),
                ('Invoice trigger','split invoices')]
    if waiting=='trigger':
        return [('Tax Invoice','Tax Invoice')]
    if state.get('completed') and state.get('route')=='intake':
        return [('Add more passengers','add more passengers'),('Download current batch','download current batch'),('New batch','new batch')]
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
            st.markdown('Hi, I’m **AG**, your operations assistant. What can I do for you? Attach multiple PDF/Excel/Word files with the paperclip or paste data directly. For example:\n\n- Convert these PDFs to Dolphin portal Excel.\n- Merge these reports.\n- Download these policies hub-wise.\n- Split this policy PDF every 4 pages.\n- Merge these PDFs in upload order.')
    for i,message in enumerate(history):_draw(message,i)
    selected=_choice_buttons(state,history)
    value=st.chat_input('Type a command or paste data; attach files here',key='assistant_request',accept_file='multiple',file_type=['pdf','xlsx','xls','docx','csv','tsv','txt','md'])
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
