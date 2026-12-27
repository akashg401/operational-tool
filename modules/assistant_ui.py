"""Chat-native operations assistant: one message composer, all files in chat."""
import streamlit as st
from modules.assistant_dialog import new_task,advance


def _draw(message,index):
    role=message['role']
    with st.chat_message(role):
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


def render_assistant():
    st.header('AI Operations Assistant')
    st.caption('Chat, attach files, paste passenger data, and get results directly here — no separate tool screens.')
    if 'operations_chat_task' not in st.session_state:st.session_state['operations_chat_task']=new_task()
    if 'operations_chat_history' not in st.session_state:st.session_state['operations_chat_history']=[]
    state=st.session_state['operations_chat_task'];history=st.session_state['operations_chat_history']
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
        with st.chat_message('assistant'):
            st.markdown('What can I do for you? Attach multiple PDF/Excel/Word files with the paperclip or paste data directly. For example:\n\n- Convert these PDFs to Dolphin portal Excel.\n- Merge these reports.\n- Download these policies hub-wise.\n- Split this policy PDF every 4 pages.\n- Merge these PDFs in upload order.')
    for i,message in enumerate(history):_draw(message,i)
    value=st.chat_input('Type a command or paste data; attach files here',key='assistant_request',accept_file='multiple',file_type=['pdf','xlsx','xls','docx','csv','tsv','txt'])
    if value is None:return
    if isinstance(value,str):text=value;files=[]
    else:text=value.text or '';files=list(value.files or [])
    user={'role':'user','text':text,'attachments':[f.name for f in files]}
    history.append(user);_draw(user,len(history)-1)
    # Attachment contents are held exclusively in the current user's session.
    with st.spinner('Working on your request…'):
        response=advance(state,text,[(f.name,f.getvalue()) for f in files])
    answer={'role':'assistant',**response};history.append(answer);_draw(answer,len(history)-1)
    try:status_slot.caption(f'Open-source local model: {model_status()} · ₹0 API cost')
    except Exception:pass
