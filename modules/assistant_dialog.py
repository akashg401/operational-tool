"""Conversation controller for the zero-cost operations assistant.

All operations are explicit, bounded workflows; neither model output nor pasted
content becomes executable code. State belongs to one Streamlit user session.
"""
from __future__ import annotations
import hashlib
import re
from pathlib import Path
from modules.assistant_engine import classify, ROUTES

ROUTE_NAMES={r.key:r.title for r in ROUTES}
SUPPORTED={'intake':{'.xlsx','.xls','.docx','.pdf','.csv','.tsv','.txt','.md'},'report_merger':{'.xlsx'},'policy':{'.xlsx'},'split':{'.pdf'},'merge':{'.pdf'}}
MAX_UPLOAD_BYTES=200*1024*1024
MAX_FILES=50
MAX_TEXT=150_000


def new_task():
    return {'route':None,'files':[],'pasted':'','options':{},'awaiting':None,'suggested_route':None,'completed':False,'records':None,'issues':None}


def _reply(message, **extra):
    return {'message':message,'outputs':[], 'preview':None, **extra}


def _data_like(text):
    # A single short command is not treated as passenger data. Preserve all
    # multiline values, including tabular and Markdown email forms.
    if '\n' not in text: return False
    return bool(re.search(r'(?im)^\s*(?:\|\s*)?(?:pax\s*[-#:]?\s*\d+|name(?: as per passport)?|full name|passenger name|passport(?: no| number)?|date of birth|dob|mobile(?: number)?|travel (?:start|end|dates?))\b',text) or (any(c in text for c in ('\t','|',',')) and len(re.findall(r'(?i)\b(?:passport|dob|name|date of birth|gender)\b',text))>=2))


def _parse_options(text, options, awaiting=None, instruction=None):
    command=text if instruction is None else instruction
    low=' '.join(command.casefold().split())
    if re.search(r'\bdolphin\b',low) and not re.search(r'\bglobal\b',low): options['portal']='Dolphin portal'
    elif re.search(r'\bglobal\b',low) and not re.search(r'\bdolphin\b',low): options['portal']='Global portal'
    # Explicit shared defaults only; values in actual passenger forms are not interpreted as common defaults.
    defaults=options.setdefault('defaults',{})
    for line in text.splitlines():
        m=re.match(r'\s*(?:common\s+|all (?:passengers|rows)\s+)(start date|end date|travel start date|travel end date|address|cr(?: reference(?: number)?)?)\s*[:=]\s*(.+)\s*$',line,re.I)
        if not m:
            m=re.match(r'\s*(start date|end date|travel start date|travel end date|address|cr(?: reference(?: number)?)?)\s+for all\s*[:=]\s*(.+)\s*$',line,re.I)
        if m:
            field=m.group(1).lower();key='start_date' if 'start' in field else 'end_date' if 'end' in field else 'address_line_1' if field=='address' else 'cr_reference';defaults[key]=m.group(2).strip()
    if re.search(r'\bhub[ -]?wise\b|\bby hub\b|\bgroup(?:ed)? by hub\b',low): options['hub_wise']=True
    if re.search(r'\b(?:flat|no hub|single folder|without hub)\b',low): options['hub_wise']=False
    if awaiting=='hub_wise' and low in ('yes','y','yes please','group','grouped'): options['hub_wise']=True
    if awaiting=='hub_wise' and low in ('no','n','no thanks','no please'): options['hub_wise']=False
    if re.search(r'\b(?:travel protection card|detect by card|card detection|auto detect cards)\b',low): options['split_mode']='card'
    if re.search(r'\binvoice\b|\binvoices\b',low): options['split_mode']='invoice'
    trigger=re.search(r'(?i)(?:trigger|marker|starts? with|split by)\s*[:=]?\s*[\"“](.+?)[\"”]',text)
    if not trigger:
        trigger=re.search(r'(?im)\b(?:trigger|marker)\s*[:=]\s*([^\n]+)',text)
    if trigger:
        options['trigger']=trigger.group(1).strip();options['split_mode']='invoice'
    if awaiting=='trigger' and text.strip() and not trigger and not _data_like(text):
        options['trigger']=text.strip();options['split_mode']='invoice'
    m=re.search(r'\b(?:every|fixed(?: at)?|split (?:into|by))\s+(\d{1,3})\s*(?:pages?)?\b|\b(\d{1,3})\s+pages?\b',low)
    if m or (awaiting=='split_mode' and low.isdigit()):
        n=int((m.group(1) or m.group(2)) if m else low)
        if 1<=n<=1000: options['split_mode']='fixed';options['pages_per_document']=n
    batch=re.search(r'\b(?:batches? of|batch size(?: of)?|per batch)\s*[:=]?\s*(\d{1,4})\b',low)
    if batch and 1<=int(batch.group(1))<=10000:options['batch_size']=int(batch.group(1))
    return options


def _add_files(state, files):
    current=state['files']; seen={(n,hashlib.sha256(b).digest()) for n,b in current}
    for name,data in files:
        name=Path(str(name)).name; data=bytes(data)
        if Path(name).suffix.lower() not in set.union(*SUPPORTED.values()): return f'{name} is not a supported file type.'
        key=(name,hashlib.sha256(data).digest())
        if key not in seen:
            if len(current)>=MAX_FILES or sum(len(b) for _,b in current)+len(data)>MAX_UPLOAD_BYTES:
                return 'This batch is too large for the free hosting limit. Start a new task and split it into smaller batches (maximum 50 files / 200 MB).'
            current.append((name,data));seen.add(key)
    return None


def _model_route(command, deterministic):
    # Local model receives the instruction line only, never attachment contents
    # or pasted passenger rows. Rules take precedence for known commands.
    if not command: return deterministic
    try:
        from modules.assistant_local_llm import classify_local
        predicted=classify_local(command[:500])
    except Exception:
        predicted=None
    # Model is a constrained intent aid, not an authorization mechanism.
    if deterministic: return deterministic
    return predicted if predicted in ROUTE_NAMES else None


def _explicit_correction(state, text):
    """Apply only explicitly named fields and row numbers to an existing result."""
    if state.get('records') is None: return None
    match=re.match(r'(?is)^\s*(?:row\s+(\d+)|all\s+(?:rows|passengers))\s+(.+?)\s*[:=]\s*(.+?)\s*$',text)
    if not match: return None
    from modules.universal_intake import map_intake_header, validate_intake
    import pandas as pd
    field=map_intake_header(match.group(2)); records=state['records'].copy()
    if not field or field not in records.columns or field.startswith('source_'):
        return _reply('I could not identify that field. Use, for example, `Row 1 Date of Birth: 01/02/1990` or `All rows CR Reference Number: …`.')
    row=match.group(1);value=match.group(3).strip()
    if row and not 1<=int(row)<=len(records): return _reply(f'Choose a row between 1 and {len(records)}.')
    if row: records.loc[records.index[int(row)-1],field]=value
    else: records.loc[:,field]=value
    current=validate_intake(records)
    original=state.get('issues')
    # Preserve source-level warnings; do not conceal extraction uncertainty.
    if original is not None and 'row_index' in original.columns:
        source=original[original['row_index'].isna()]
        current=pd.concat([source,current],ignore_index=True)
    from modules.assistant_actions import export_intake_result
    result=export_intake_result(records,current,state['options'].get('portal','Dolphin portal'))
    state['records']=records;state['issues']=current
    result['message']='Correction applied. '+result['message'];return result


def _append_requested(command):
    low=' '.join(command.casefold().split())
    return bool(re.search(r"\b(?:add|append|include|insert)\b",low) and
                (re.search(r"\b(?:more|same|batch|passengers?|pax|pdfs?|records?|files?|these|this|them|details)\b",low)
                 or low in ('add','append','include')) or
                re.search(r"\b(?:more passengers|more pdfs|same batch|combine with existing|add to existing)\b",low))


def _append_turn(state, text, attachments, data, command):
    """Maintain a reviewed intake batch through subsequent uploads and pastes."""
    count=len(state['records'])
    if not attachments and not data:
        state['awaiting']='append_files'
        return _reply(f'Your current batch has {count} passenger record(s). Attach the additional PDFs/Excel/Word files or paste more passenger details here; I will add them to the same workbook.')
    # Use a temporary staging list; an invalid new file must not replace the
    # active batch or remove any of its previously reviewed records.
    staged=new_task()
    err=_add_files(staged,attachments)
    if err:
        return _reply(f'{err} Your existing {count} passenger record(s) are unchanged.')
    invalid=[name for name,_ in staged['files'] if Path(name).suffix.lower() not in SUPPORTED['intake']]
    if invalid:
        return _reply('Unsupported intake file(s): '+', '.join(invalid)+f'. Your existing {count} passenger record(s) are unchanged.')
    from copy import deepcopy
    options=deepcopy(state['options'])
    _parse_options(text, options, instruction=command if data else text)
    try:
        from modules.assistant_actions import append_intake_result
        result=append_intake_result(state['records'],state['issues'],staged['files'],text if data else '',options)
    except Exception as exc:
        state['awaiting']='append_files'
        return _reply(f'I could not add these inputs ({type(exc).__name__}). Your existing {count} passenger record(s) are unchanged. Please retry the new files.')
    if result.get('append_failed'):
        state['awaiting']='append_files'
    else:
        state['records']=result['records'];state['issues']=result['issues'];state['options']=options
        state['awaiting']=None
    return result


def advance(state, text='', attachments=(), executor=None):
    """Process one chat turn. An injected executor makes the dialog testable."""
    text=str(text or '').strip()
    if len(text)>MAX_TEXT:return _reply('The pasted text is too large. Attach it as a TXT/CSV or split it into smaller batches.')
    if text.casefold() in ('clear','reset','start over','new task','new batch','start new batch','cancel') and not attachments:
        state.clear();state.update(new_task());return _reply('Ready for a new task. Type a command and attach files or paste data.')
    correction=_explicit_correction(state,text) if not attachments else None
    if correction is not None:return correction
    # Re-export the same reviewed intake in another portal format if requested.
    if state.get('completed') and state.get('records') is not None and not attachments and re.fullmatch(r'(?i)(?:export (?:as |to )?)?(?:dolphin(?: portal| xlsx)?|global(?: portal| csv)?)',text):
        from modules.assistant_actions import export_intake_result
        portal='Global portal' if 'global' in text.casefold() else 'Dolphin portal'
        state['options']['portal']=portal
        return export_intake_result(state['records'],state['issues'],portal)
    # Separate the instruction from pasted data: never send the remaining rows to a model.
    data=_data_like(text)
    command=text.splitlines()[0] if data else text
    if data and re.match(r'(?i)^(?:name|passport|pax|dob|date of birth)\b',command):command=''
    detected,notice=classify(command)
    if 'do not issue' in notice:
        return _reply(notice)
    active=state.get('completed') and state.get('route')=='intake' and state.get('records') is not None
    if active:
        explicit_new=bool(re.search(r"\b(?:new|separate|fresh)\s+(?:task|batch|workbook|file)\b|\bstart over\b",command,re.I))
        if explicit_new:
            state.clear();state.update(new_task())
        else:
            requested=_append_requested(command)
            other_route=detected is not None and detected.key!='intake'
            if requested or ((attachments or data) and not other_route):
                return _append_turn(state,text,attachments,data,command)
            if not other_route and re.search(r"\b(?:download|export|give|prepare)\b.*\b(?:current|final|latest|combined|all|excel|workbook|batch)\b",command,re.I):
                from modules.assistant_actions import _export_with_batches
                return _export_with_batches(state['records'],state['issues'],state['options'])
            if not other_route:
                return _reply(f'Your current batch contains {len(state["records"])} passenger record(s). Attach more files or paste more passenger details to add to it, request a correction, or choose New batch for a separate workbook.')
    # Do not call the model for a short reply to a targeted question unless a
    # deterministic new task is actually requested.
    waiting=state.get('awaiting')
    route=detected.key if detected else None
    confirmed=waiting=='confirm_route' and command.casefold() in ('yes','y','confirm','correct','yes please')
    declined=waiting=='confirm_route' and command.casefold() in ('no','n','no thanks')
    if confirmed:
        route=state.pop('suggested_route',None)
    elif declined:
        state['suggested_route']=None;state['awaiting']='command'
        return _reply('Which operation did you intend? Describe the task in your own words; your files remain attached.')
    elif not route and waiting in (None,'command') and (not state.get('route') or state.get('completed')) and not data:
        suggestion=_model_route(command,None)
        if suggestion:
            if state.get('completed'):
                state.clear();state.update(new_task())
            err=_add_files(state,attachments)
            if err:return _reply(err)
            state['awaiting']='confirm_route';state['suggested_route']=suggestion
            _parse_options(text,state['options'])
            return _reply(f'Did you mean **{ROUTE_NAMES[suggestion]}**? Reply yes to confirm, or describe a different task.')
    elif route:
        route=_model_route(command,route)
    if not route and (data or attachments or state.get('files')):
        if re.search(r'\b(?:excel|xlsx|csv|portal)\b',command,re.I) and not re.search(r'\b(?:merge|report)\b',command,re.I):route='intake'
        elif data and not state.get('route'): route='intake'
    if state.get('completed'):
        if route or attachments or data:
            state.clear();state.update(new_task())
        else:
            return _reply('That task is complete. Type a new command with files, or correct an intake record using `Row 1 Field: value`.')
    if route and state.get('route') and route!=state['route']:
        # A new explicit operation starts a fresh task; do not reuse files from
        # the unrelated operation without a fresh instruction/attachment.
        state.clear();state.update(new_task())
    if route: state['route']=route
    err=_add_files(state,attachments)
    if err:return _reply(err)
    if data:state['pasted']=(state['pasted']+'\n'+text).strip()
    if not state.get('route'):
        state['awaiting']='command'
        return _reply('What should I do with these files? Ask me to format passenger details, merge policy reports, download policy PDFs, split PDFs or merge PDFs.')
    route=state['route'];options=_parse_options(text,state['options'],waiting,instruction=command if data else text)
    if route=='intake' and 'portal' not in options:
        state['awaiting']='portal';return _reply('Which output format should I prepare: **Dolphin XLSX** or **Global CSV**?')
    if route=='split' and 'split_mode' not in options:
        state['awaiting']='split_mode';return _reply('How should I split the PDF? Reply with a fixed page count (e.g. `4 pages`), `detect by TRAVEL PROTECTION CARD`, or `invoice trigger: Tax Invoice`.')
    if route=='split' and options.get('split_mode')=='invoice' and not options.get('trigger'):
        state['awaiting']='trigger';return _reply('What text marks the first page of each invoice? Reply with the exact header, e.g. `Tax Invoice`.')
    if route=='policy' and 'hub_wise' not in options:
        state['awaiting']='hub_wise';return _reply('Should I organize the downloaded PDFs **hub-wise**, or place them in one flat folder? Reply `hub-wise` or `flat`.')
    valid=SUPPORTED[route];bad=[name for name,_ in state['files'] if Path(name).suffix.lower() not in valid]
    if bad:
        state['awaiting']='files';state['files']=[(n,b) for n,b in state['files'] if n not in bad]
        return _reply('These attachments do not match this task: '+', '.join(bad)+'. Attach '+', '.join(sorted(valid))+' files and send your command again.')
    if not state['files'] and not (route=='intake' and state['pasted']):
        state['awaiting']='files';return _reply('Attach the files here'+(' or paste passenger details into this chat' if route=='intake' else '')+'. I will process them in this conversation.')
    if route=='merge' and len(state['files'])<2:
        state['awaiting']='files';return _reply('Attach at least two PDF files in the desired order. The first file is already included.')
    if route=='report_merger' and len(state['files'])<2:
        state['awaiting']='files';return _reply('Attach at least two policy reports to merge. The first report is already included.')
    if route!='intake' and state['pasted']:
        return _reply('This operation needs files, not pasted passenger details. Type `new task` if you meant passenger intake.')
    state['awaiting']=None
    if executor is None:
        from modules.assistant_actions import execute_action
        executor=execute_action
    try:
        result=executor(route,state['files'],state['pasted'],options)
    except Exception as exc:
        state['awaiting']='files';return _reply(f'I could not finish {ROUTE_NAMES[route]} ({type(exc).__name__}). The input remains in this session; check the files or type `new task`.')
    records=result.get('records')
    has_records=records is not None and len(records)>0
    if route=='intake' and not has_records:
        state['awaiting']='files'
        result['message']+='\n\nAttach a clearer source or paste labeled details here; I will try again.'
        return result
    if result.get('outputs') or has_records:
        state['completed']=True;state['files']=[];state['pasted']=''
        if route=='intake':
            state['records']=result.get('records');state['issues']=result.get('issues')
            if state['records'] is not None and len(state['records']):
                issues=result.get('issues')
                if issues is not None and not issues.empty and {'severity','field','row_index'}.issubset(issues.columns):
                    errors=issues[(issues['severity']=='error') & issues['row_index'].notna()]
                    if not errors.empty:
                        parts=[f"Row {int(x.row_index)} {x.field.replace('_',' ')}" for x in errors.head(5).itertuples()]
                        result['message']+='\n\nPlease confirm or correct: '+', '.join(parts)+'.'
                result['message']+='\n\nTo correct a value, reply `Row 1 Date of Birth: 01/02/1990` or `All rows CR Reference Number: …`. Add more files or paste more details to keep this batch open; type New batch for a separate workbook.'
    return result
