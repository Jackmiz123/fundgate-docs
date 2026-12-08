"""Ness Capital Modern-Clean renderer.
Takes a filled contract .docx (bytes) + the form data dict and renders the
Ness-branded contract to PDF via headless Chromium. Legal text comes straight
from the filled document, so every form input flows through unchanged.
"""
import zipfile, io, re, os, base64, html as H, tempfile
_HERE=os.path.dirname(os.path.abspath(__file__))
LOGO='data:image/png;base64,'+base64.b64encode(open(os.path.join(_HERE,'ness_capital_logo.png'),'rb').read()).decode()
TXT=re.compile(r'<w:t(?: [^>]*)?>(.*?)</w:t>')
esc=lambda s: H.escape(s or '')

def _blocks_from_docx(docx_bytes):
    xml=zipfile.ZipFile(io.BytesIO(docx_bytes)).read('word/document.xml').decode('utf-8','ignore')
    body=xml.split('<w:body>')[1].split('</w:body>')[0]
    raw=re.findall(r'<w:p\b.*?</w:p>|<w:tbl>.*?</w:tbl>', body, re.DOTALL)
    out=[]
    for p in raw:
        m=re.search(r'<w:pStyle w:val="([^"]+)"',p)
        s=m.group(1) if m else ('TBL' if p[:5]=='<w:tbl' else 'Normal')
        t=re.sub(r'\s+',' ',''.join(TXT.findall(p))).strip()
        out.append((s,t,p))   # keep raw block XML for rich (bold/underline) rendering
    return out

def rich_runs(block_xml):
    """Render a paragraph's runs preserving bold + underline (used for the addendum)."""
    parts=[]
    for r in re.findall(r'<w:r\b.*?</w:r>', block_xml, re.DOTALL):
        t=''.join(TXT.findall(r))
        if not t: continue
        b=('<w:b/>' in r) or ('<w:b ' in r)
        u='<w:u ' in r
        seg=esc(t)
        if u: seg=f'<u>{seg}</u>'
        if b: seg=f'<b>{seg}</b>'
        parts.append(seg)
    s=''.join(parts)
    return re.sub(r'\s+',' ',s).strip() or esc(re.sub(r'\s+',' ',''.join(TXT.findall(block_xml))).strip())

# ---- components -------------------------------------------------------------
def topbar(title, sub):
    return (f'<div class=topbar><img src="{LOGO}"><div class=doc>'
            f'<div class=t>{esc(title)}</div><div class=d>{esc(sub)}</div></div></div>')

def apx_header(name):
    return (f'<div class="apxhdr pb"><img src="{LOGO}">'
            f'<div class="apxname">{esc(name)}</div></div>')

def _sigrow(sig_lbl='Signature'):
    return ('<div class="sigrow">'
            f'<div class="sigcell sig"><div class="sigln"></div><div class="siglbl">{sig_lbl}</div></div>'
            '<div class="sigcell dt"><div class="sigln"></div><div class="siglbl">Date</div></div></div>')

def sig_block(name='', printcap=''):
    nm=f'<div class="signame">{esc(name)}</div>' if name and name!=' ' else ''
    pc=f'<div class="sigprint">{esc(printcap)}</div>' if printcap else ''
    return f'<div class="sigbox">{_sigrow()}{nm}{pc}</div>'

def ach_freq_box(data):
    daily=(data.get('dealType')=='daily')
    freq='Daily' if daily else 'Weekly'
    amt=data.get('Specific_Daily_Amount','') if daily else data.get('Specific_Weekly_Amount','')
    desc='debited every business day' if daily else 'debited one business day per week'
    return ('<div class="freqbar">'
            f'<span><b>ACH Debit Amount:</b> {esc(amt)}</span>'
            f'<span><b>Frequency:</b> {esc(freq)}</span>'
            f'<span>({esc(desc)})</span></div>')

def ness_sig_box():
    return ('<div class="sigbox"><div class="gbhd">Purchaser: Ness Capital</div>'
            +_sigrow('Authorized Signature')+
            '<div class="gfrow" style="margin-top:8px"><span class="gflab">Name:</span><span class="gfval"></span></div>'
            '<div class="gfrow"><span class="gflab">Title:</span><span class="gfval"></span></div></div>')

def print_caption(t, name):
    t2=t.replace('(Signature)','').strip()
    m=re.match(r'\(([^)]*)\)\s*:?\s*(.*)', t2)
    if m:
        lab=m.group(1).strip(); val=m.group(2).strip().rstrip(':').strip()
        return f'{lab}: {val}' if val else f'{lab}: {name}'
    return t2

def initials_field(two=False):
    blanks='<span class="initblank"></span>'+('<span class="initblank"></span>' if two else '')
    return f'<div class="initbox"><span class="initlab">MERCHANT INITIALS</span>{blanks}</div>'

def form_fields(t):
    labs=list(re.finditer(r"([A-Za-z][\w /()*’'&.#-]*?:)", t))
    rows=[]
    for i,m in enumerate(labs):
        vs=m.end(); ve=labs[i+1].start() if i+1<len(labs) else len(t)
        rows.append((m.group(1), t[vs:ve].strip()))
    return rows

def render_form(t):
    rows=form_fields(t)
    if not rows: return f'<p class="para">{esc(t)}</p>'
    return '<div class=form>'+''.join(
        f'<div class=frow><span class=flab>{esc(l)}</span><span class=fval>{esc(v)}</span></div>'
        for l,v in rows)+'</div>'

def split_known(t, labels):
    pos=sorted((t.find(l), l) for l in labels if t.find(l)>=0)
    rows=[]
    for i,(p,l) in enumerate(pos):
        ve=pos[i+1][0] if i+1<len(pos) else len(t)
        rows.append((l, t[p+len(l):ve].strip()))
    return rows

def field_pair(t, labels):
    rows=split_known(t, labels)
    cells=''.join(f'<div class=fpcell><span class=flab>{esc(l)}</span><span class=fval>{esc(v)}</span></div>' for l,v in rows)
    return f'<div class=fpair>{cells}</div>'

# guaranty execution block (built from data so it is clean + reliable)
def guaranty_block(data):
    legal=data.get('Merchant_Legal_Name',''); dba=data.get('Merchant_DBA','')
    biz=f'{legal} DBA {dba}' if dba and dba.upper()!=legal.upper() else legal
    def line(lbl,val):
        return (f'<div class=gfrow><span class=gflab>{esc(lbl)}</span>'
                f'<span class=gfval>{esc(val)}</span></div>')
    def merch_box(n, agreedby, title):
        return ('<div class="gbox"><div class="gbhd">MERCHANT (#%d)</div>'%n
          + line('Business Name:', biz) + line('Agreed to by:', agreedby) + line('Its (Title):', title)
          + sig_block() + '</div>')
    def guar_box(n, name):
        return ('<div class="gbox"><div class="gbhd">OWNER / GUARANTOR #%d</div>'%n
          + line('By (Print Name):', name) + line('SSN #:', '') + line("Driver's License Number:", '')
          + sig_block() + '</div>')
    out =merch_box(1, data.get('Owner_Guarantor_1',''), data.get('Title','')) + guar_box(1, data.get('Owner_Guarantor_1',''))
    if data.get('twoSigners') and data.get('Owner_Guarantor_2'):
        out+=merch_box(2, data.get('Owner_Guarantor_2',''), data.get('Title_2','')) + guar_box(2, data.get('Owner_Guarantor_2',''))
    return out

# ---- fee table --------------------------------------------------------------
FEE_NAMES=['ACH Program Fee (deducted from purchase price)','Origination Fee (deducted from purchase price)',
    'NSF Fee (Standard)','Rejected and/or stopped ACH','Bank Change Fee','Blocked Account',
    'Stacking Fee','Default Fee','Monthly Maintenance Fee']

def _money(s):
    try: return float(re.sub(r'[^0-9.]','',str(s) or '0') or 0)
    except ValueError: return 0.0

def _fee_amount(data, kind):
    """Show the ACH/Origination fee exactly as entered on the site: the percent
    if a percent was entered, or the dollar amount if a dollar was entered."""
    pct_k='ACH_Program_Fee_Percentage' if kind=='ACH' else 'Origination_Fee_Percentage'
    mode_k='ACH_Program_Fee_Mode' if kind=='ACH' else 'Origination_Fee_Mode'
    raw=(data.get(pct_k,'') or '').strip()
    mode=(data.get(mode_k,'pct') or 'pct').lower()
    if not raw: return '(deducted from purchase price)'
    if mode=='dollar':
        return f'${_money(raw):,.2f} (deducted from purchase price)'
    return f'{raw.rstrip("%").strip()}% (deducted from purchase price)'

def fee_name_of(t):
    for n in FEE_NAMES:
        if t.startswith(n): return n
    return None

def render_fee_table(rows):
    body=''
    for name,detail in rows:
        name=name.replace(' (deducted from purchase price)','')
        detail=detail.strip()
        detail=re.sub(r'^[\s\-–—:]+','',detail)        # drop leading "-"/":" separator (fixes "-$2,500")
        detail=re.sub(r'([0-9%])([A-Z][a-z])', r'\1 \2', detail)  # unglue "$2,500When" -> "$2,500 When"
        body+=(f'<div class=feerow><div class=feename>{esc(name)}</div>'
               f'<div class=feedet>{esc(detail)}</div></div>')
    return f'<div class=feetbl>{body}</div>'

# ---- cover ------------------------------------------------------------------
MERCH=[('Merchant’s Legal Name','Merchant_Legal_Name'),('D/B/A','Merchant_DBA'),
('State of Incorporation/Organization','State_of_Organization'),('Type of entity','Entity_Type'),
('Address of Executive Offices','Executive_Office_Address'),('Mailing Address','Mailing_Address'),
('Date business started (mm/yy)','Business_Start_Date'),('Federal ID#','Federal_EIN')]

def _fmt_date(s):
    s=(s or '').strip()
    m=re.match(r'(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})', s)
    if m:
        mo,da,yr=int(m.group(1)),int(m.group(2)),m.group(3)
        if len(yr)==2: yr='20'+yr
        months=['January','February','March','April','May','June','July','August','September','October','November','December']
        if 1<=mo<=12: return f'{months[mo-1]} {da}, {yr}'
    return s

def cover(data, deal):
    cards=[('Amount of Purchase Price Paid to Merchant','Purchase_Price'),
           ('Amount of Purchased Receipt ("Purchased Amount")','Purchased_Amount'),
           ('Specified Percentage','Specified_Percentage')]
    if deal=='daily': cards.append(('Specific Daily Amount (Estimated)','Specific_Daily_Amount'))
    else: cards += [('Specific Weekly Amount (Estimated)','Specific_Weekly_Amount'),('Specific Daily Amount (Estimated)','Specific_Daily_Amount')]
    agr=data.get('Agreement_Date','')
    intro=('This "Agreement" or ("Merchant Agreement") dated %s between, Ness Capital ("Purchaser"), the Merchant listed below ("Merchant"), and each Guarantor identified below (each a "Guarantor"). Purchaser, Merchant and each Guarantor are sometimes referred to in this Agreement individually as a "Party" and collectively as the "Parties." Capitalized terms used in this Agreement shall have the respective meanings given to them in Section 5 of the attached Terms and Conditions (the "Terms"). The Terms are hereby incorporated into and made a part of this Agreement as if set forth in this Agreement in full.'%esc(agr))
    amt='Daily' if deal=='daily' else 'Weekly'
    explain=('The Specific Daily/Weekly Amount is an initial estimate of your average daily sales revenue multiplied by the Specified Percentage. We will debit the Specific Daily/Weekly Amount from your Specified Account each Business Day or one Business Day per week (if weekly), subject to your actual revenue. We based the Initial Specific Daily/Weekly Amount on information you provided or made available to us to calculate your average revenue over a period of time prior to the date of this Agreement. Please refer to Section 3 of this Agreement for how you can adjust the Specific Daily Amount.')
    # merchant grid values print uppercase to match the contract body
    mrows=''.join(f'<div class=mrow><div class=ml>{esc(l)}</div><div class=mv>{esc((data.get(k,"") or "").upper())}</div></div>' for l,k in MERCH)
    cds=''.join(f'<div class=card><div class=k>{esc(l)}</div><div class=v>{esc(data.get(k,""))}</div></div>' for l,k in cards)
    return (topbar('Sale of Future Receipts Agreement','Dated '+_fmt_date(agr))+
        '<div class=prov>Ness Capital &nbsp;&bull;&nbsp; 1202 Avenue U, Suite 1175, Brooklyn NY 11229 &nbsp;&bull;&nbsp; 347-566-8865 &nbsp;&bull;&nbsp; admin@nesscapitalfunding.com</div>'+
        f'<div class=intro>{esc(intro)}</div><div class=sec-h>Merchant Information</div>{mrows}'+
        f'<div class=cards>{cds}</div>'+
        f'<div class=explain><b>What is the Initial Specific {amt} Amount?</b><br>{esc(explain)}</div>')

# ---- body -------------------------------------------------------------------
PB=['AGREEMENT TERMS AND CONDITIONS','Section 12. Personal Guaranty',
    'By their signatures below']
def is_pb(t): return any(t.startswith(x) for x in PB)
BANK_FIELDS=('Name of Bank:','Security Question','Signature Owner:')

def render_body(blocks, data):
    start=next((i for i,(s,t,_x) in enumerate(blocks) if t.startswith('IN CONSIDERATION')), 32)
    out=[]; section=None; fee_rows=[]; fee_cur=None; pending_dear=None; skipping=False; pending_sig=None; sig_started=False; voided_done=False; asig_open=False; sigpage_open=False
    def flush_sig():
        nonlocal pending_sig
        if pending_sig is not None:
            out.append(sig_block(pending_sig)); pending_sig=None
    def flush_fee():
        nonlocal fee_rows,fee_cur
        if fee_cur: fee_rows.append(fee_cur); fee_cur=None
        if fee_rows: out.append(render_fee_table(fee_rows)); fee_rows=[]
    for s,t,xblk in blocks[start:]:
        if not t:
            continue
        if t.startswith('Dear Merchant'):   # salutation precedes its Appendix C header in XML order
            pending_dear=t; continue
        # ---- section switches ----
        if t.startswith('Ness Capital APPENDIX A'):
            flush_sig(); skipping=False; section='feeA'; out.append(apx_header('Appendix A · Fee Structure')); continue
        if t.startswith('Ness Capital APPENDIX B'):
            flush_fee(); section='apxB'; out.append(apx_header('Appendix B · ACH Authorization'))
            out.append(ach_freq_box(data)); continue
        if t.startswith('APPENDIX C'):
            section='bank'; out.append(apx_header('Appendix C · Bank Login Authorization')); continue
        if t.startswith('CONSUMER NOTICE'):
            flush_sig(); section='consumer'
            out.append(apx_header('Consumer Notice')); out.append(f'<p class="noticehd">{esc(t)}</p>'); continue
        if t.startswith('ADDENDUM TO MERCHANT'):
            section='addendum'; out.append(apx_header('Addendum to Merchant Cash Advance Agreement')); continue
        # ---- fee section ----
        if section=='feeA':
            if t.startswith('THE FEE STRUCTURE'): out.append('<p class="subh">The Fee Structure</p>'); continue
            if t.startswith('Merchant Initials'):
                flush_fee(); out.append(initials_field(data.get("twoSigners"))); continue
            nm=fee_name_of(t)
            if nm:
                if fee_cur: fee_rows.append(fee_cur)
                det=t[len(nm):]
                if nm.startswith('ACH Program Fee'): det=_fee_amount(data,'ACH')
                elif nm.startswith('Origination Fee'): det=_fee_amount(data,'Origination')
                fee_cur=[nm, det]
            else:
                if fee_cur: fee_cur[1]+=' '+t
                else: out.append(f'<p class="para">{esc(t)}</p>')
            continue
        # ---- ACH (Appendix B) section : must fit on ONE page, 1 or 2 signers ----
        if section=='apxB':
            if t.startswith('Transfer Funds To/From'):
                out.append('<p class="subh" style="margin:9px 0 3px">Transfer Funds To / From</p>'); continue
            if any(t.startswith(x) for x in ('Name of Bank:','ABA Transit','Checking Account',"Merchant's Name:")):
                out.append(render_form(t)); continue
            if t.startswith('Print Name:'):
                out.append(field_pair(t, ['Print Name:','Print Title:'])); continue
            if t.startswith("Merchant's Tax ID:"):
                out.append(field_pair(t, ["Merchant's Tax ID:",'Date:'])); continue
            if t.startswith('Signature of Authorized Representative'):
                out.append('<div class="achsig"><div class="achsiglab">Signature of Authorized Representative</div>'+sig_block('')+'</div>'); continue
            if t.startswith('[Attached Voided Check'):
                if not voided_done:
                    out.append('<div class="voidbox">Attach Voided Check Here</div>'); voided_done=True
                continue
            out.append(f'<p class="achpara">{esc(t)}</p>'); continue
        # ---- bank section ----
        if section=='bank':
            if t.startswith('Dear Merchant'): pending_dear=t; continue
            if t.startswith('Bank Login'):
                out.append(f'<p class="subh">{esc(t)}</p>')
                if pending_dear: out.append(f'<p class="para">{esc(pending_dear)}</p>'); pending_dear=None
                continue
            if any(t.startswith(x) for x in BANK_FIELDS):
                out.append(render_form(t)); continue
        # ---- guaranty execution block (a table split into fragments) ----
        # guaranty_block already renders BOTH guarantors, so render it once and
        # skip any further guaranty tables (signer-2 block) until Appendix A.
        if (not skipping) and 'Business Name:' in t and 'Agreed to by' in t:
            flush_sig(); out.append('<div class="pb"></div>'+guaranty_block(data)); skipping=True; continue
        if skipping:
            continue
        # a pending "By:" sig that is NOT followed by a print-name line -> flush
        if pending_sig is not None and not t.startswith('(Print Name'):
            flush_sig()
        # ---- generic ----
        br=' pb' if is_pb(t) else ''
        big=' big' if section=='addendum' else ''
        if t.startswith('(Print Name'):
            name=pending_sig or ''
            out.append(sig_block(name, print_caption(t, name))); pending_sig=None; continue
        if t.startswith('By their signatures below'):
            out.append('<div class="pb"></div><div class="asig">')
            out.append(f'<p class="para">{esc(t)}</p>'); asig_open=True; continue
        if t.startswith('Purchaser: Ness Capital'):
            out.append(ness_sig_box()); continue
        if t.startswith('Agreement of Merchant:'):
            if not sig_started:
                out.append('<div class="pb"></div><div class="sigpage">'); sig_started=True; sigpage_open=True
            out.append(f'<p class="para">{esc(t)}</p>'); continue
        if t.startswith('AGREEMENT TERMS AND CONDITIONS') and sigpage_open:
            out.append('</div>'); sigpage_open=False
            out.append(f'<p class="subh pb">{esc(t)}</p>'); continue
        if t.startswith('Merchant Initials'):
            out.append(initials_field(data.get("twoSigners"))); continue
        if re.match(r'Section \d+\.',t) or (s=='Heading2' and re.match(r'Section \d+\.',t)):
            out.append(f'<h2 class="sec{br}">{esc(t)}</h2>')
        elif t.startswith('By:'):
            pending_sig=t[3:].strip() or ' '
        elif re.match(r'^\d+\.\d+',t):
            m=re.match(r'^(\d+\.\d+)\s*(.*)',t,re.DOTALL)
            out.append(f'<div class="num{big}"><div class="nn">{esc(m.group(1))}</div><div class="nt">{esc(m.group(2))}</div></div>')
        elif re.match(r'^\([a-z]\)',t):
            m=re.match(r'^(\([a-z]\))\s*(.*)',t,re.DOTALL)
            out.append(f'<div class="num{big}"><div class="nn sm">{esc(m.group(1))}</div><div class="nt">{esc(m.group(2))}</div></div>')
        elif t.startswith('IN CONSIDERATION'):
            out.append(f'<p class="consid">{esc(t)}</p>')
        elif (t.isupper() and len(t)<80):
            out.append(f'<p class="subh{br}">{esc(t)}</p>')
        else:
            inner=rich_runs(xblk) if section=='addendum' else esc(t)
            out.append(f'<p class="para{big}{br}">{inner}</p>')
    flush_sig(); flush_fee()
    if asig_open: out.append('</div>')
    if sigpage_open: out.append('</div>')
    return '\n'.join(out)

CSS='''
@page{size:Letter;margin:0.6in 0.72in}*{box-sizing:border-box}
body{margin:0;font-family:Georgia,"Times New Roman",serif;color:#16231c;font-size:9.8pt;line-height:1.5}
.topbar{display:flex;justify-content:space-between;align-items:center;border-bottom:3px solid #0F5132;padding-bottom:9px;margin-bottom:6px}
.topbar img{height:38px}
.doc{text-align:right;font-family:Arial,sans-serif}
.doc .t{font-size:11pt;font-weight:700;color:#0F5132}
.doc .d{font-size:8.5pt;color:#7b8a80}
.apxhdr{display:flex;justify-content:space-between;align-items:center;border-bottom:3px solid #0F5132;padding-bottom:9px;margin-bottom:16px}
.apxhdr img{height:34px}
.apxname{font-family:Arial,sans-serif;font-weight:700;color:#7b8a80;font-size:10pt;letter-spacing:1px;text-transform:uppercase}
.prov{font-family:Arial,sans-serif;font-size:8pt;color:#7b8a80;text-align:right;margin-bottom:13px}
.intro{text-align:justify;margin-bottom:13px}
.sec-h{font-family:Arial,sans-serif;font-size:9.5pt;font-weight:700;color:#0F5132;text-transform:uppercase;letter-spacing:.8px;border-bottom:1px solid #dbe4de;padding-bottom:4px;margin:4px 0 9px}
.mrow{display:flex;padding:3px 0;border-bottom:1px solid #eef2ef}
.ml{flex:0 0 42%;color:#7b8a80;font-family:Arial,sans-serif;font-size:8.5pt}
.mv{flex:1;font-weight:700}
.cards{display:flex;gap:7px;margin:14px 0 6px}
.card{flex:1;border:1px solid #dbe4de;border-top:3px solid #C9A227;border-radius:7px;padding:9px 7px;display:flex;flex-direction:column}
.card .k{font-family:Arial,sans-serif;font-size:6.5pt;color:#7b8a80;text-transform:uppercase;letter-spacing:.3px;line-height:1.25;flex:1}
.card .v{font-family:Arial,sans-serif;font-size:12pt;font-weight:800;color:#0F5132;margin-top:8px}
.explain{font-size:8.5pt;color:#4a5a50;background:#f4f8f5;border-left:3px solid #C9A227;padding:8px 10px;margin:12px 0;border-radius:0 6px 6px 0}
.consid{text-align:justify;font-weight:600;margin:14px 0}
h2.sec{font-family:Arial,sans-serif;font-size:10pt;color:#0F5132;text-transform:uppercase;letter-spacing:.6px;border-bottom:1px solid #dbe4de;padding-bottom:3px;margin:15px 0 8px}
.num{display:flex;gap:9px;text-align:justify;margin-bottom:5px}
.num .nn{flex:0 0 32px;font-weight:700;font-family:Arial,sans-serif;color:#C9A227}
.num .nn.sm{flex:0 0 26px}
.num .nt{flex:1}
.para{text-align:justify;margin:5px 0}
.subh{font-family:Arial,sans-serif;font-weight:700;color:#16231c;font-size:9pt;letter-spacing:.4px;margin:13px 0 4px}
/* fee table (enlarged) */
.feetbl{border:1px solid #dbe4de;border-radius:8px;overflow:hidden;margin:10px 0 14px}
.feerow{display:flex;border-bottom:1px solid #eef2ef}
.feerow:last-child{border-bottom:none}
.feerow:nth-child(even){background:#f7faf8}
.feename{flex:0 0 33%;font-family:Arial,sans-serif;font-weight:700;color:#0F5132;font-size:10pt;padding:13px 12px;border-left:4px solid #C9A227}
.feedet{flex:1;padding:13px 14px;font-size:10.5pt;line-height:1.5}
/* addendum enlarged */
.big{font-size:11pt;line-height:1.6}
.num.big{margin-bottom:9px}
/* consumer notice heading */
.noticehd{font-family:Arial,sans-serif;font-weight:800;color:#0F5132;font-size:12pt;text-align:center;letter-spacing:.5px;margin:4px 0 10px}
/* ACH page (compact so it stays one page for 1 or 2 signers) */
.achpara{text-align:justify;margin:3px 0;font-size:8.2pt;line-height:1.28}
.achsig{margin:4px 0}
.achsiglab{font-family:Arial,sans-serif;font-weight:600;font-size:8pt;color:#16231c;margin-bottom:1px}
.achsig .sigbox{padding:6px 12px 5px;margin:2px 0}
.achsig .sigln{height:15px}
.voidbox{border:1.5px dashed #c3cfc8;border-radius:8px;color:#9aa8a0;font-family:Arial,sans-serif;font-size:8.5pt;text-align:center;padding:10px;margin:5px 0}
/* signature boxes: tall signing line, label UNDER the line */
.sigbox{border:1px solid #dbe4de;border-top:3px solid #C9A227;border-radius:7px;padding:12px 15px 10px;margin:9px 0}
.sigrow{display:flex;gap:24px;align-items:flex-end}
.sigcell{display:flex;flex-direction:column}
.sigcell.sig{flex:1}
.sigcell.dt{flex:0 0 150px}
.sigln{border-bottom:1.4px solid #16231c;height:32px}
.siglbl{font-family:Arial,sans-serif;font-size:7.5pt;color:#7b8a80;margin-top:3px}
.signame{font-weight:700;margin-top:8px;min-height:12px}
.sigprint{font-family:Arial,sans-serif;font-size:8.5pt;color:#16231c;margin-top:6px;padding-top:6px;border-top:1px dashed #dbe4de}
/* guaranty boxes a touch tighter so Merchant#1/Owner#1/Merchant#2/Owner#2 fit one page */
.gbox{padding:11px 15px}
.gbox .sigln{height:26px}
.gbox .gfrow{margin:4px 0}
/* two-column field pair (ACH signature block) */
.fpair{display:flex;gap:26px;margin:5px 0}
.fpcell{flex:1;display:flex;align-items:flex-end;gap:8px}
.fpcell .flab{flex:0 0 auto;font-family:Arial,sans-serif;font-size:8.5pt;color:#16231c;font-weight:600;white-space:nowrap}
.fpcell .fval{flex:1;border-bottom:1.2px solid #c3cfc8;min-height:15px;font-weight:700;padding-bottom:1px}
/* guaranty */
.gbox{border:1px solid #dbe4de;border-radius:8px;padding:11px 15px;margin:9px 0}
.gbhd{font-family:Arial,sans-serif;font-weight:700;color:#0F5132;font-size:9pt;letter-spacing:.5px;text-transform:uppercase;margin-bottom:6px}
.gfrow{display:flex;align-items:flex-end;gap:10px;margin:4px 0}
.gflab{flex:0 0 34%;font-family:Arial,sans-serif;font-size:8.5pt;color:#16231c;font-weight:600}
.gfval{flex:1;border-bottom:1.1px solid #c3cfc8;min-height:15px;font-weight:700;padding-bottom:1px}
/* bank form */
.form{margin:10px 0}
.frow{display:flex;align-items:flex-end;gap:10px;margin:5px 0}
.flab{flex:0 0 38%;font-family:Arial,sans-serif;font-size:8.5pt;color:#16231c;font-weight:600}
.fval{flex:1;border-bottom:1.2px solid #c3cfc8;min-height:15px;font-weight:700;padding-bottom:1px}
/* initials (prominent) */
.initbox{display:flex;justify-content:flex-end;align-items:center;gap:14px;margin:16px 0 4px;
  background:#f4f8f5;border:1px solid #dbe4de;border-left:4px solid #C9A227;border-radius:7px;padding:11px 16px}
.initlab{font-family:Arial,sans-serif;font-size:10pt;color:#0F5132;font-weight:800;letter-spacing:.6px}
.initblank{width:150px;border-bottom:2px solid #16231c;height:24px}
/* addendum signature area: compact so all signatures fit the last page */
.asig .sigbox{padding:6px 12px 5px;margin:4px 0}
.asig .sigln{height:24px}
.asig .sigbox{margin:7px 0}
.asig .subh{margin:11px 0 3px}
.asig .para,.asig .para.big{margin:3px 0}
/* signature page: keep all signer boxes on one page (compact) */
.sigpage .sigbox{padding:8px 14px 7px;margin:7px 0}
.sigpage .sigln{height:22px}
.sigpage .signame{margin-top:5px}
.sigpage .sigprint{margin-top:5px;padding-top:5px}
.sigpage .para{margin:4px 0}
.sigpage .subh{margin:9px 0 2px}
/* ACH frequency summary (compact single bar) */
.freqbar{display:flex;gap:22px;flex-wrap:wrap;background:#f4f8f5;border-left:4px solid #C9A227;border-radius:0 6px 6px 0;padding:7px 12px;margin:4px 0 10px;font-family:Arial,sans-serif;font-size:9pt;color:#16231c}
.freqbar b{color:#0F5132}
.asig .signame{margin-top:3px;min-height:0}
.asig .sigcap{margin-top:0}
.asig .para,.asig .para.big{font-size:8.6pt;line-height:1.3;margin:2px 0}
.asig .subh{margin:8px 0 2px;font-size:8.6pt}
.asig .gbhd{margin-bottom:4px}
.asig .gfrow{margin:3px 0}
.pb{page-break-before:always}
'''

def build_html(docx_bytes, data):
    deal=(data.get('dealType') or 'weekly').lower()
    blocks=_blocks_from_docx(docx_bytes)
    return (f'<!doctype html><html><head><meta charset=utf-8><style>{CSS}</style></head>'
            f'<body>{cover(data,deal)}\n{render_body(blocks,data)}</body></html>')

def render_pdf(docx_bytes, data):
    """Render the Ness Modern-Clean contract to PDF bytes from a filled .docx
    and the form data dict."""
    html=build_html(docx_bytes, data)
    from playwright.sync_api import sync_playwright
    fd,hp=tempfile.mkstemp(suffix='.html'); os.write(fd, html.encode('utf-8')); os.close(fd)
    try:
        with sync_playwright() as p:
            b=p.chromium.launch(args=['--no-sandbox','--disable-dev-shm-usage'])
            pg=b.new_page(); pg.goto('file://'+hp); pg.wait_for_timeout(400)
            # Page numbers are stamped on the FINAL assembled PDF (contract +
            # any prepended disclosure) so numbering is continuous across the
            # whole document — see _stamp_page_numbers in server.py.
            pdf=pg.pdf(format='Letter', print_background=True); b.close()
        return pdf
    finally:
        try: os.remove(hp)
        except OSError: pass
