"""Free intent router: local, deterministic, no network calls or API credentials.

It deliberately abstains on ambiguous requests and never performs an issuance,
payment, or external communication. An optional local model can be added later.
"""
from dataclasses import dataclass
import re

@dataclass(frozen=True)
class Route:
    key: str
    title: str
    description: str
    examples: tuple[str, ...]

ROUTES = (
    Route('intake','Universal Passenger Intake','Convert Excel, Word, PDFs, passport photos and pasted passenger details into portal-ready exports.',('format passengers for dolphin','prepare portal format','convert omp forms to global portal','merge passenger files','extract pax data','convert pasted details to excel','format csv','convert pdf to excel','convert pdfs to excel','convert pdf to portal format','extract passport copies','extract passports to excel','read passport images','arrange passport details in portal format')),
    Route('report_merger','Policy Report Merger','Combine issued-policy reports and preserve policy hyperlinks.',('merge policy reports','combine issuance reports','consolidate policy report','merge assistance programme reports')),
    Route('policy','Policy Downloader','Download policy PDFs from a supported report and organize by hub.',('download policies','download policy pdfs','bulk download issued policies','hub wise policy download')),
    Route('split','PDF Splitter','Split combined policy or invoice PDFs.',('split pdf','split merged policy pdf','split invoices','separate policy documents','extract individual policies')),
    Route('merge','PDF Merger','Combine PDF documents in the selected order.',('merge pdf','combine pdf files','join pdfs','merge documents')),
)

PATTERNS = {
 'intake': (r'\b(pax|passengers?|travellers?|travelers?|omp|intake|portal|dolphin|global|passports?)\b', r'\b(format|extract|convert|prepare|standardize|standardise|combine|merge|clean|process|arrange|pull|read|scan|ocr|excel|csv)\b'),
 'report_merger': (r'\b(reports?|mis|issuance|assistance programme)\b', r'\b(merge|combine|consolidat\w*|append)\b'),
 'policy': (r'\b(polic\w*|issued|hub|assistance programme)\b', r'\b(download|retrieve|fetch|save)\b'),
 'split': (r'\b(split|separate|individual|divide)\b', r'\b(pdf|pdfs|invoice\w*|polic\w*|document\w*)\b'),
 'merge': (r'\b(merge|combine|join|append)\b', r'\b(pdf|pdfs|documents?)\b'),
}

# A restricted workflow classifier; user text cannot supply callable code or URLs.
def classify(text: str) -> tuple[Route | None, str]:
    text = ' '.join(str(text).lower().split())
    if not text:
        return None, 'Enter the operation you want to perform.'
    if re.search(r'\b(issue|cancel|endorse|pay|purchase|email|send)\s+(?:the\s+)?(?:a\s+)?(?:new\s+)?(?:polic(?:y|ies)|payment|customer|client)',text):
        return None, 'I can prepare and validate files, but I do not issue, cancel, endorse, pay for or send policies.'
    scores = []
    for route in ROUTES:
        matches=sum(bool(re.search(p,text)) for p in PATTERNS[route.key])
        exact=any(example in text for example in route.examples)
        score=matches + (3 if exact else 0)
        # A portal instruction alone is specific enough to route.
        if route.key=='intake' and re.search(r'\b(portal format|dolphin portal|global portal|upload[- ]ready)\b',text): score+=2
        if route.key=='intake' and re.search(r'\bpdfs?\b',text) and re.search(r'\b(excel|xlsx|csv|portal)\b',text) and re.search(r'\b(convert|extract|format|prepare|transform)\b',text): score+=3
        scores.append((score,route))
    scores.sort(key=lambda item:item[0],reverse=True)
    first,route=scores[0]
    # Do not resolve requests spanning more than one tool without a choice.
    if first<2 or first==scores[1][0]:
        return None, 'I could not identify one supported workflow. Choose a tool or describe one operation at a time.'
    return route, f'Identified workflow: {route.title}.'


def suggested_portal(text: str) -> str:
    return 'Global portal' if re.search(r'\bglobal\b',text or '',re.I) and not re.search(r'\bdolphin\b',text or '',re.I) else 'Dolphin portal'


def local_model_enabled() -> bool:
    """Explicit local deployment option; never contacts a remote AI provider."""
    import os
    return os.getenv('TOOLKIT_LOCAL_AI','').strip()=='1'


def route_request(text: str) -> tuple[Route | None, str]:
    """Use a local instruction model for unclear requests only, when enabled.

    It receives the operation request, never attached document bytes. Outputs are
    restricted to a route enum; no code or operation is executed by the model.
    """
    route, notice=classify(text)
    if route or not local_model_enabled() or not text.strip() or 'do not issue' in notice:
        return route,notice
    import json
    from urllib.request import Request,build_opener,ProxyHandler,HTTPRedirectHandler
    class NoRedirect(HTTPRedirectHandler):
        def redirect_request(self,*args,**kwargs): return None
    allowed=[r.key for r in ROUTES]+['unknown']
    payload={'model':'qwen2.5:1.5b','stream':False,'format':{'type':'object','properties':{'route':{'type':'string','enum':allowed}},'required':['route']},'options':{'temperature':0,'num_predict':48},'messages':[{'role':'system','content':'Classify one requested workflow only. Return unknown for multiple tasks, unrelated questions, issuing/cancelling policies, payments or email. Available operations: '+ '; '.join(r.key+': '+r.description for r in ROUTES)},{'role':'user','content':text[:1000]}]}
    try:
        request=Request('http://127.0.0.1:11434/api/chat',json.dumps(payload).encode(),{'Content-Type':'application/json'})
        opener=build_opener(ProxyHandler({}),NoRedirect())
        with opener.open(request,timeout=20) as resp:
            response=json.loads(resp.read(32768))
        chosen=json.loads(response['message']['content'])['route']
        route=next((r for r in ROUTES if r.key==chosen),None)
        if route: return route,f'Local AI suggests: {route.title}. Check the selected workflow before processing.'
    except Exception:
        return None,notice+' Local model was unavailable; select a workflow directly.'
    return None,notice
