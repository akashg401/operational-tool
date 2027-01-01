"""Conversation controller for the zero-cost operations assistant.

All operations are explicit, bounded workflows; neither model output nor pasted
content becomes executable code. State belongs to one Streamlit user session.
"""
from __future__ import annotations
import hashlib
import re
from pathlib import Path
from modules.assistant_engine import classify, ROUTES
from modules.passport_intake import IMAGE_SUFFIXES

ROUTE_NAMES={r.key:r.title for r in ROUTES}
SUPPORTED={'intake':{'.xlsx','.xls','.docx','.pdf','.csv','.tsv','.txt','.md'}|IMAGE_SUFFIXES,'report_merger':{'.xlsx'},'policy':{'.xlsx'},'split':{'.pdf'},'merge':{'.pdf'}}
MAX_UPLOAD_BYTES=200*1024*1024
MAX_FILES=50
MAX_TEXT=150_000


def new_task():
    return {'route':None,'files':[],'pasted':'','options':{},'awaiting':None,'suggested_route':None,'completed':False,'records':None,'issues':None,'chain':None,'last_artifact':None}


def _reply(message, **extra):
    return {'message':message,'outputs':[], 'preview':None, **extra}


# Explicit common labels can be supplied on separate lines or together.
# Do not pass these commands (which can contain personal contact details) to
# the passenger parser / local language model as if they were a passenger row.
_SHARED_FIELD = (r"(?:travel\s+start\s+date|travel\s+end\s+date|start\s+date|end\s+date|"
                 r"address|cr(?:\s+reference(?:\s+number)?)?|"
                 r"email\s+and\s+(?:phone|mobile)(?:\s+number)?|"
                 r"(?:phone|mobile)(?:\s+number)?\s+and\s+email|"
                 r"email(?:\s+address)?|(?:phone|mobile)(?:\s+number)?)")
_SHARED_LABEL = re.compile(r"(?<!\S)(?:(?:common\s+|all\s+(?:passengers|rows)\s+)("
                           + _SHARED_FIELD + r")|(" + _SHARED_FIELD +
                           r")\s+for\s+all(?:\s+(?:passengers|rows))?)\s*[:=]\s*", re.I)
_EMAIL_TOKEN = re.compile(r"[A-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Z0-9.-]+\.[A-Z]{2,}",re.I)
_PHONE_TOKEN = re.compile(r"(?<!\d)(?:\+91[ -]?)?[6-9]\d(?:[ -]?\d){8}(?!\d)")
def _plain_mail_links(value):
    return re.sub(r"\[([^\]]+)\]\(mailto:[^)]+\)",r"\1",value,flags=re.I)


def _shared_fields(text):
    defaults = {}
    remaining = []
    for line in text.splitlines():
        markers = list(_SHARED_LABEL.finditer(line))
        if not markers:
            if not re.match(r"^\s*📎\s+",line):
                remaining.append(line)
            continue
        if line[:markers[0].start()].strip():
            remaining.append(line[:markers[0].start()].rstrip())
        for i,m in enumerate(markers):
            field = " ".join((m.group(1) or m.group(2)).lower().split())
            value = _plain_mail_links(line[m.end():markers[i+1].start() if i+1<len(markers) else len(line)].strip())
            if not value:
                continue
            if "email" in field:
                matches = set(x.lower() for x in _EMAIL_TOKEN.findall(value))
                if len(matches)==1:
                    defaults["email"] = matches.pop()
            if "phone" in field or "mobile" in field:
                value_without_email = _EMAIL_TOKEN.sub("",value)
                matches = {re.sub(r"\D","",v)[-10:] for v in _PHONE_TOKEN.findall(value_without_email)}
                if len(matches)==1:
                    defaults["mobile_number"] = matches.pop()
            if "email" in field or "phone" in field or "mobile" in field:
                continue
            key = ("start_date" if "start" in field else "end_date" if "end" in field else
                   "address_line_1" if field=="address" else "cr_reference")
            defaults[key] = value
    return defaults, "\n".join(remaining).strip()


def _data_like(text):
    # A single short command is not treated as passenger data. Preserve all
    # multiline values, including tabular and Markdown email forms.
    if '\n' not in text: return False
    return bool(re.search(r'(?im)^\s*(?:\|\s*)?(?:pax\s*[-#:]?\s*\d+|name(?: as per passport)?|full name|passenger name|passport(?: no| number)?|date of birth|dob|mobile(?: number)?|travel (?:start|end|dates?))\b',text) or (any(c in text for c in ('\t','|',',')) and len(re.findall(r'(?i)\b(?:passport|dob|name|date of birth|gender)\b',text))>=2))


def _source_sheet_choice(command):
    """Only explicit commands can toggle reference-column export."""
    low = " ".join(command.casefold().split())
    field = r"source[ _-]+sheet(?:[ _-]+name)?(?:[ _-]+column)?"
    if re.search(r"\b(?:without|exclude|omit|remove|hide|no|do not include|don't include|not include)\s+(?:the\s+)?" + field + r"\b", low):
        return False
    if re.search(r"\b" + field + r"\s*[:=]\s*(?:no|false|off)\b", low):
        return False
    if re.search(r"\b(?:include|add|with|show|keep|retain)\s+(?:the\s+)?" + field + r"\b", low):
        return True
    if re.search(r"\b" + field + r"\s*[:=]\s*(?:yes|true|on)\b", low):
        return True
    if re.fullmatch(field + r"(?:\s+(?:also|please))?[.!]?", low):
        return True
    return None


def _parse_options(text, options, awaiting=None, instruction=None):
    command=_shared_fields(text)[1] if instruction is None else instruction
    low=' '.join(command.casefold().split())
    if re.search(r'\bdolphin\b',low) and not re.search(r'\bglobal\b',low): options['portal']='Dolphin portal'
    elif re.search(r'\bglobal\b',low) and not re.search(r'\bdolphin\b',low): options['portal']='Global portal'
    source_sheet_choice = _source_sheet_choice(command)
    if source_sheet_choice is not None:
        options['include_source_sheet'] = source_sheet_choice
    # Explicit shared defaults only; retain per-passenger values.
    shared, _ = _shared_fields(text)
    options.setdefault('defaults',{}).update(shared)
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
    from modules.assistant_actions import _export_with_batches
    result=_export_with_batches(records,current,state['options'])
    state['records']=records;state['issues']=current
    result['message']='Correction applied. '+result['message'];return result


def _append_requested(command):
    low=' '.join(command.casefold().split())
    return bool(re.search(r"\b(?:add|append|include|insert)\b",low) and
                (re.search(r"\b(?:more|same|batch|passengers?|pax|pdfs?|records?|files?|these|this|them|details)\b",low)
                 or low in ('add','append','include')) or
                re.search(r"\b(?:more passengers|more pdfs|same batch|combine with existing|add to existing)\b",low))


def _apply_missing_defaults(records, options):
    from modules.pax.normalizer import normalize_date
    updated=records.copy()
    from modules.pax.config import DEFAULT_VALUES
    fields={"start_date","end_date","address_line_1","cr_reference","email","mobile_number"}
    for field,value in (options.get("defaults") or {}).items():
        if field not in fields or field not in updated.columns or not value:continue
        if field in ("start_date","end_date"):value=normalize_date(value)
        current=updated[field].fillna("").astype(str).str.strip()
        missing=current.eq("")
        if field in ("email","mobile_number"):
            missing |= current.str.casefold().eq(DEFAULT_VALUES[field].casefold())
        updated.loc[missing,field]=value
        if field=="address_line_1" and missing.any() and "pincode" in updated.columns:
            # Apply location logic when a common address arrives after OCR.
            pin = re.search(r"\b\d{6}\b",value)
            if pin:
                missing_pin = missing & updated["pincode"].fillna("").astype(str).str.strip().eq("")
                updated.loc[missing_pin,"pincode"]=pin.group()
                try:
                    from modules.assistant_actions import PIN_MASTER
                    from modules.pax.lookup import PinLookup
                    location=PinLookup(PIN_MASTER).get_location(pin.group())
                    for key in ("city","district","state","country"):
                        if key in updated and location.get(key):
                            blank = missing_pin & updated[key].fillna("").astype(str).str.strip().eq("")
                            updated.loc[blank,key]=location[key]
                except (OSError, ValueError, KeyError):
                    # Preserve the supplied address/PIN; validation flags unknown location.
                    pass
    return updated


def _apply_active_common_details(state, text):
    # Only explicit Common ... / ... for all labels are interpreted; a casual
    # statement or a pasted passenger field is never applied to the entire batch.
    from copy import deepcopy
    old=state["options"]
    updated=deepcopy(old)
    _parse_options(text,updated)
    if updated.get("defaults",{})==old.get("defaults",{}):return None
    from modules.universal_intake import validate_intake
    import pandas as pd
    from modules.assistant_actions import _export_with_batches
    records=_apply_missing_defaults(state["records"],updated)
    current=validate_intake(records)
    original=state.get("issues")
    if original is not None and "row_index" in original.columns:
        source=original[original["row_index"].isna()]
        from modules.pax.config import DEFAULT_VALUES
        for field in ("email","mobile_number"):
            if field in updated.get("defaults",{}) and not records[field].eq(DEFAULT_VALUES[field]).any():
                source=source[~(source["field"].eq(field) & source["issue"].eq("Portal fallback value inserted; confirm before issuance"))]
        current=pd.concat([source,current],ignore_index=True)
    state["records"]=records;state["issues"]=current;state["options"]=updated
    result=_export_with_batches(records,current,updated)
    result["message"]="Common details applied only to missing passenger values. "+result["message"]
    return result


def _append_turn(state, text, attachments, data, command):
    """Maintain a reviewed intake batch through subsequent uploads and pastes."""
    count=len(state['records'])
    if not attachments and not data:
        state['awaiting']='append_files'
        return _reply(f'Your current batch has {count} passenger record(s). Attach the additional passport photos/PDFs/Excel/Word files or paste more passenger details here; I will add them to the same workbook.')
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
    _parse_options(text, options, instruction=command)
    try:
        from modules.assistant_actions import append_intake_result
        result=append_intake_result(_apply_missing_defaults(state['records'],options),state['issues'],staged['files'],_shared_fields(text)[1] if data else '',options)
    except Exception as exc:
        state['awaiting']='append_files'
        return _reply(f'I could not add these inputs ({type(exc).__name__}). Your existing {count} passenger record(s) are unchanged. Please retry the new files.')
    if result.get('append_failed'):
        state['awaiting']='append_files'
    else:
        state['records']=result['records'];state['issues']=result['issues'];state['options']=options
        state['awaiting']=None
    return result


# Compatible two-step workflows only; never let a model invent an action chain.
_CHAIN_SEPARATOR = re.compile(
    r"\s*(?:\band then\b|\bthen\b|\bfollowed by\b|\bafter that\b|"
    r"\band\s+(?=(?:download|export|save|split|merge|convert|format|send|email|issue|cancel|pay)\b))\s*",
    re.I,
)


def _download_kind(command, first="report_merger"):
    text = " ".join(command.casefold().split())
    if not re.search(r"\b(?:download|export|save|get|give|return)\b", text):
        return None
    if first == "report_merger" and re.search(r"\b(?:policies|policy pdfs?|pdfs?|policy documents|issued polic\w*)\b", text):
        return "policy"
    if re.search(r"\b(?:xlsx|excel|workbooks?|reports?|csv|merged file)\b", text):
        return "return"
    if first in ("merge", "intake"):
        return "return"
    return "clarify"


def _first_chain_route(command, attachments):
    low = command.casefold()
    merge = bool(re.search(r"\b(?:merge|combine|consolidate|append)\b", low))
    intake = bool(re.search(r"\b(?:passengers?|pax|portal|dolphin|global|omp|passports?)\b", low))
    if merge and not intake and re.search(r"\b(?:excels?|xlsx|workbooks?|reports?|issuance|assistance programme)\b", low):
        return "report_merger"
    if merge and not intake and re.search(r"\b(?:pdfs?|documents?)\b", low):
        return "merge"
    if merge and not intake and attachments and all(Path(n).suffix.lower()==".xlsx" for n,_ in attachments):
        return "report_merger"
    if merge and not intake and attachments and all(Path(n).suffix.lower()==".pdf" for n,_ in attachments):
        return "merge"
    route, notice = classify(command)
    return route.key if route else None


def _chain_request(command, attachments):
    pieces = [part.strip(" ;,") for part in _CHAIN_SEPARATOR.split(command) if part.strip(" ;,")]
    if len(pieces) < 2:
        return None
    if not re.search(r"\b(?:merge|combine|consolidate|append|format|convert|prepare|extract|download|split|export)\b", pieces[0], re.I):
        return None
    if len(pieces) != 2:
        return {"error":"I can run two compatible operations in sequence. Try: merge Excel policy reports, then download policy PDFs hub-wise."}
    first = _first_chain_route(pieces[0], attachments)
    if first is None:
        return {"error":"I couldn't identify the first step. Specify merge Excel policy reports, format passenger intake, or merge PDFs."}
    next_action = _download_kind(pieces[1], first)
    if first == "merge" and re.search(r"\b(?:split|separate|divide)\b", pieces[1], re.I):
        next_action = "split"
    if next_action is None or first not in ("report_merger", "merge", "intake"):
        return {"error":"That sequence is not supported safely in one command. I can merge policy reports then download their PDFs, merge PDFs then split them, or prepare passenger intake then export it."}
    return {"first":first,"next":next_action}


def _artifact(result, route):
    """Select an actual result document, never a processing issue CSV."""
    for out in result.get("outputs", []):
        mime = out.get("mime", "")
        name = out.get("name", "")
        if route == "report_merger" and mime == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":
            return name, out["data"], mime
        if route == "merge" and mime == "application/pdf":
            return name, out["data"], mime
        if route in ("policy", "split") and mime == "application/zip":
            return name, out["data"], mime
    return None


def _artifact_result(artifact, message):
    name, data, mime = artifact
    return _reply(message, outputs=[{"name":name, "data":data, "mime":mime}])


def _join_results(first, second):
    if first is None:
        return second
    outputs = list(first.get("outputs", []))
    used = {o["name"].casefold() for o in outputs}
    for output in second.get("outputs", []):
        out=output.copy()
        original=out["name"]
        if original.casefold() in used:
            stem=Path(original).stem; suffix=Path(original).suffix
            number=2
            while f"{stem}_{number}{suffix}".casefold() in used:
                number+=1
            out["name"]=f"{stem}_{number}{suffix}"
        used.add(out["name"].casefold()); outputs.append(out)
    result=first.copy(); result.update(second); result["outputs"]=outputs
    if second.get("preview") is None: result["preview"]=first.get("preview")
    result["message"]=first["message"]+"\n\n"+second["message"]
    return result


def _chain_prompt(state, key, message, result=None):
    state["awaiting"]=key
    return _join_results(result, _reply(message))


def _chain_finish(state):
    state["chain"]=None
    state["completed"]=True
    state["awaiting"]=None
    state["files"]=[]
    state["pasted"]=""


def _execute_chain_step(executor, route, files, pasted, options):
    if executor is None:
        from modules.assistant_actions import execute_action
        executor=execute_action
    return executor(route, files, pasted, options)


def _chain_continue(state, text, attachments, data=False, executor=None):
    chain=state["chain"]
    first=chain["first"]
    old_waiting=state.get("awaiting")
    options=state["options"]
    _parse_options(text, options, old_waiting, instruction=_shared_fields(text)[1].splitlines()[0] if data else _shared_fields(text)[1])
    first_result=None
    if chain["stage"]=="first":
        err=_add_files(state, attachments)
        if err: return _reply(err)
        if first=="intake" and data: state["pasted"]=(state["pasted"]+"\n"+_shared_fields(text)[1]).strip()
        invalid=[n for n,_ in state["files"] if Path(n).suffix.lower() not in SUPPORTED[first]]
        if invalid:
            state["files"]=[(n,b) for n,b in state["files"] if n not in invalid]
            return _chain_prompt(state,"files","These attachments do not match the first step: "+", ".join(invalid)+". Upload the required file type; other inputs remain attached.")
        if first=="intake" and "portal" not in options:
            return _chain_prompt(state,"portal","Which output format should I prepare: Dolphin XLSX or Global CSV?")
        if first in ("report_merger","merge") and len(state["files"])<2:
            noun="policy-report Excel workbooks" if first=="report_merger" else "PDFs"
            return _chain_prompt(state,"files",f"Attach at least two {noun}. I will keep the intermediate result and continue the second step in this chat.")
        if first=="intake" and not state["files"] and not state["pasted"]:
            return _chain_prompt(state,"files","Attach passenger files or paste labeled data here.")
        try:
            first_result=_execute_chain_step(executor, first, state["files"], state["pasted"], options)
        except Exception as exc:
            return _chain_prompt(state,"files",f"The first step failed ({type(exc).__name__}). Inputs remain attached; check them or retry.")
        if first=="intake":
            rec=first_result.get("records")
            if rec is None or len(rec)==0:
                return _chain_prompt(state,"files","No passenger records were found. Attach clearer sources and retry.",first_result)
            state["records"]=rec; state["issues"]=first_result.get("issues")
            _chain_finish(state)
            first_result["message"]+="\n\nYou can correct rows or add more files to this same passenger batch."
            return first_result
        artifact=_artifact(first_result,first)
        if artifact is None:
            return _chain_prompt(state,"files","The first step did not produce a merged file. I will not perform the second step until it succeeds.",first_result)
        state["last_artifact"]=artifact; chain["artifact"]=artifact
        state["files"]=[]; state["pasted"]=""
        chain["stage"]="second"
        issues=first_result.get("issues")
        chain["partial"]=issues is not None and not getattr(issues,"empty",True)
        state["last_artifact_partial"]=chain["partial"]
        state["awaiting"]=None
    else:
        if attachments:
            return _reply("This chain is waiting on the merged intermediate file. To use another attachment, type New task first; the merged workbook remains available.")
        if old_waiting=="chain_partial":
            if not re.fullmatch(r"\s*(?:yes|confirm|continue|proceed)(?:\s+(?:please|with (?:the )?(?:merged report|merged file|available report|partial report)))?\s*[.!]?\s*",text,re.I):
                return _chain_prompt(state,"chain_partial","Please confirm whether to continue with the available merged file, or start a New task.")
            chain["partial"]=False
        elif old_waiting=="chain_retry":
            if not re.fullmatch(r"\s*(?:retry|try again|continue)(?:\s+please)?\s*[.!]?\s*",text,re.I):
                return _chain_prompt(state,"chain_retry","Reply Retry to use the existing intermediate file, or New task.")
        elif old_waiting=="chain_download":
            selected=_download_kind(text,first)
            if selected not in ("return","policy"):
                return _chain_prompt(state,"chain_download","Choose Download merged Excel or Download policy PDFs. The merged file is retained.")
            chain["next"]=selected
        state["awaiting"]=None

    next_action=chain["next"]
    artifact=chain["artifact"]
    if next_action=="clarify":
        return _chain_prompt(state,"chain_download","The merged Excel is available here. Should I return just that merged workbook, or download the policy PDFs linked inside it?",first_result)
    if next_action=="return":
        _chain_finish(state)
        if first_result is not None:
            first_result["message"]+="\n\nYour merged file is ready to download."
            return first_result
        return _artifact_result(artifact,"Here is the same merged file. No further download from policy links was performed.")
    if chain.get("partial"):
        return _chain_prompt(state,"chain_partial","The first step produced a partial merge. Continue using only the records/pages included in the merged file, or start a New task?",first_result)
    if next_action=="policy" and "hub_wise" not in options:
        return _chain_prompt(state,"hub_wise","Should I download the policy PDFs hub-wise, or place them in one flat folder? I will use the merged report already created.",first_result)
    if next_action=="split":
        if "split_mode" not in options:
            return _chain_prompt(state,"split_mode","How should I split the merged PDF: a fixed page count, travel protection card, or invoice trigger?",first_result)
        if options["split_mode"]=="invoice" and not options.get("trigger"):
            return _chain_prompt(state,"trigger","What text identifies the start of each invoice?",first_result)
    try:
        result=_execute_chain_step(executor,next_action,[(artifact[0],artifact[1])],"",options)
    except Exception as exc:
        return _chain_prompt(state,"chain_retry",f"The next step failed ({type(exc).__name__}). The intermediate file is retained. Reply Retry to try again.",first_result)
    if _artifact(result,next_action) is None:
        return _chain_prompt(state,"chain_retry","The next step produced no downloadable archive. The merged file is retained; retry or start a New task.",_join_results(first_result,result))
    _chain_finish(state)
    result["message"]="Step 2 complete using the merged file. "+result["message"]
    if first_result is None:
        first_result=_artifact_result(artifact,"Step 1: merged file retained.")
    return _join_results(first_result,result)


def _start_chain(state, request, text, attachments, data, executor):
    if request.get("error"):
        return _reply(request["error"])
    retained=state.get("files",[]) if not state.get("completed") and state.get("route") in (None,request["first"]) else []
    attachments=tuple(retained)+tuple(attachments)
    state.clear(); state.update(new_task())
    state["route"]=request["first"]
    state["chain"]={"first":request["first"],"next":request["next"],"stage":"first"}
    return _chain_continue(state,text,attachments,data,executor)


def _followup_chain(state, command, executor):
    artifact=state.get("last_artifact")
    first=state.get("route")
    if not artifact or first not in ("report_merger","merge"):
        return None
    action=_download_kind(command,first)
    if first=="merge" and re.search(r"^\s*(?:split|separate|divide)\b",command,re.I):
        action="split"
    if action is None:
        return None
    state["completed"]=False
    state["chain"]={"first":first,"next":action,"stage":"second","artifact":artifact,
                    "partial":state.get("last_artifact_partial",False)}
    state["awaiting"]=None
    return _chain_continue(state,command,(),False,executor)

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
        from modules.assistant_actions import _export_with_batches
        portal='Global portal' if 'global' in text.casefold() else 'Dolphin portal'
        state['options']['portal']=portal
        return _export_with_batches(state['records'],state['issues'],state['options'])
    # Separate the instruction from pasted data: never send the remaining rows to a model.
    _, clean_text=_shared_fields(text)
    data=_data_like(clean_text)
    command=clean_text.splitlines()[0] if data else clean_text
    if data and re.match(r'(?i)^(?:name|passport|pax|dob|date of birth)\b',command):command=''
    detected,notice=classify(command)
    if 'do not issue' in notice:
        return _reply(notice)
    if state.get('chain'):
        return _chain_continue(state,text,attachments,data,executor)
    request=_chain_request(command,tuple(state.get('files',[]))+tuple(attachments))
    if request:
        return _start_chain(state,request,text,attachments,data,executor)
    if state.get('completed') and not attachments and not data:
        followup=_followup_chain(state,command,executor)
        if followup is not None:return followup
    active=state.get('completed') and state.get('route')=='intake' and state.get('records') is not None
    if active:
        if not attachments:
            common_result=_apply_active_common_details(state,text)
            if common_result is not None:return common_result
        explicit_new=bool(re.search(r"\b(?:new|separate|fresh)\s+(?:task|batch|workbook|file)\b|\bstart over\b",command,re.I))
        if explicit_new:
            state.clear();state.update(new_task())
        else:
            requested=_append_requested(command)
            other_route=detected is not None and detected.key!='intake'
            if not attachments and not data and not other_route and _source_sheet_choice(command) is not None:
                from modules.assistant_actions import _export_with_batches
                _parse_options(text,state['options'],instruction=command)
                return _export_with_batches(state['records'],state['issues'],state['options'])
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
    if data:state['pasted']=(state['pasted']+'\n'+_shared_fields(text)[1]).strip()
    if not state.get('route'):
        _parse_options(text,state['options'],waiting,instruction=command)
        state['awaiting']='command'
        return _reply('What should I do with these files? Ask me to format passenger details, merge policy reports, download policy PDFs, split PDFs or merge PDFs.')
    route=state['route'];options=_parse_options(text,state['options'],waiting,instruction=command)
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
        state['awaiting']='files';return _reply('Attach the files or passport photos here'+(' or paste passenger details into this chat' if route=='intake' else '')+'. I will process them in this conversation.')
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
        if route in ('report_merger','merge'):
            artifact=_artifact(result,route)
            if artifact:
                state['last_artifact']=artifact
                source_issues=result.get('issues')
                state['last_artifact_partial']=source_issues is not None and not getattr(source_issues,'empty',True)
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
