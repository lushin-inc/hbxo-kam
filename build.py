#!/usr/bin/env python3
"""
Builds the Hubexo Key Accounts cross-sell tool.

  python3 build.py path/to/Cross-Sell_Opportunity_Analysis.xlsx

Outputs index.html + reps/<name>.html. Never hand-edit the generated pages —
change the CONFIG below (or the spreadsheet) and re-run.

To add or change a rep: edit REPS below (one entry per rep) and re-run.
To change titles/pains: edit PERSONAS below and re-run.
"""

import sys, json, html
import openpyxl

# ============================================================
# CONFIG — everything editable lives here
# ============================================================

PRIMARY_LIST_SIZE = 20   # accounts that own Wire or Monitor (recommend the sibling)
SECONDARY_LIST_SIZE = 8  # highest-score accounts on other products

PRODUCTS = ['Quest', 'Monitor', 'Wire', 'BidOcean', 'Pantera']
PRODUCT_LABELS = {'Quest': 'Quest', 'Monitor': 'Construction Monitor',
                  'Wire': 'Construction Wire', 'BidOcean': 'BidOcean', 'Pantera': 'Pantera'}

# sheet layout: (sheet name, has extra Segment column)
REPS = [
    dict(key='jon',    sheet='JON',    name='Jon Kane',        segment='BPMs',
         default_reco='Wire',
         grad=('#2563eb', '#1e40af'),
         section_grads=[('#2563eb', '#1e40af'), ('#0ea5e9', '#0369a1'), ('#4f46e5', '#3730a3')],
         has_segment_col=False),
    dict(key='kayla',  sheet='KAYLA',  name='Kayla Shabaz',    segment='Sub-Contractors',
         default_reco='Monitor',
         grad=('#ea580c', '#b45309'),
         section_grads=[('#ea580c', '#b45309'), ('#f59e0b', '#b45309'), ('#dc2626', '#991b1b')],
         has_segment_col=False),
    dict(key='susan',  sheet='SUSAN',  name='Susan Young',     segment='General Contractors',
         default_reco='Wire',
         grad=('#059669', '#065f46'),
         section_grads=[('#059669', '#065f46'), ('#0d9488', '#115e59'), ('#65a30d', '#3f6212')],
         has_segment_col=False),
    dict(key='nicole', sheet='NICOLE', name='Nicole LeClaire', segment='Specification',
         default_reco='Wire',
         grad=('#7c3aed', '#5b21b6'),
         section_grads=[('#7c3aed', '#5b21b6'), ('#9333ea', '#6b21a8'), ('#db2777', '#9d174d')],
         has_segment_col=True),
]

# What each product does — one line each, shown in a callout on every rep page
PRODUCT_DECODER = [
    ('Construction Wire', 'Commercial projects at the planning and design stage — before they hit a plan room — with owner, developer, and GC contacts.'),
    ('Construction Monitor', 'Verified building permits, updated weekly. Strong on single-family; the commercial permit side is underused and worth selling.'),
    ('Quest', 'Project leads and bid opportunities for smaller contracts. Harder sell — not the focus of this push.'),
    ('BidOcean', 'Public and private bid notifications.'),
    ('Pantera', 'Bid management and invitations to bid. Difficult sell — not the focus of this push.'),
]

# Who buys each product, per segment, and what hurts for that title.
# 'ask' is the line the rep says to their current contact to open the intro.
PERSONAS = {
 'jon': {
  'Wire': [
    dict(title='VP of Sales / National Sales Manager',
         pains=['Reps hear about commercial projects after the spec is written and the GC has picked suppliers — too late to influence anything.',
                'No forward pipeline of planned projects, so territory reps live off existing relationships.'],
         ask='Do you ever talk to whoever runs the national sales team? You ever hear them frustrated that reps find out about projects too late to get spec\u2019d in?'),
    dict(title='Architectural Services / Spec Manager',
         pains=['Wants to reach architects and owners while the design is still open, but has no way to see projects at concept stage.',
                'Spends time chasing projects that are already locked to another manufacturer.'],
         ask='Do you ever talk to the person who handles your architectural or spec work? You ever hear them wish they could get in front of projects while the design is still open?'),
    dict(title='Market Intelligence / Business Analyst',
         pains=['Leadership asks where the market is heading; they piece it together by hand from scattered sources.',
                'No clean feed of planned commercial work by region and building type.'],
         ask='Is there someone on your side who does market or business intelligence? You ever hear them complain about how manual it is to see what\u2019s being planned by region?'),
  ],
  'Monitor': [
    dict(title='Residential Channel / Territory Sales Manager',
         pains=['Builders in their territory pulled permits last week and nobody on the team called them — another supplier got there first.',
                'No week-by-week view of which builders are actually active in each market.'],
         ask='Do you ever talk to whoever runs your residential or territory sales? You ever hear them frustrated that another supplier gets to active builders first?'),
    dict(title='Marketing Director',
         pains=['Campaigns and direct mail go out to stale lists instead of the people who pulled a permit this week.',
                'Can\u2019t tie marketing spend to markets where building is actually happening.'],
         ask='Do you ever talk to your marketing lead? You ever hear them wish their lists showed who\u2019s actually building right now instead of last year?'),
    dict(title='Branch / Regional Manager (distributors)',
         pains=['Each branch guesses which builders are active in its market instead of knowing.',
                'Counter and outside sales have no shared list of who\u2019s pulling permits nearby.'],
         ask='Do you ever talk to any of the branch managers? You ever hear them say they wish they knew which builders are active around each branch?'),
  ],
 },
 'kayla': {
  'Wire': [
    dict(title='Chief Estimator / Preconstruction Manager',
         pains=['Only sees a job when a GC sends an invitation to bid — no way to get on bid lists early.',
                'Wants to see commercial projects at planning stage so they can pick which GCs to court before the bid drops.'],
         ask='Do you ever talk to your chief estimator or precon lead? You ever hear them frustrated that they only see jobs once the invite shows up?'),
    dict(title='Business Development',
         pains=['The pipeline is whoever calls — no forward view of planned projects to build a target list from.',
                'Backlog swings feast-or-famine because BD is reactive.'],
         ask='Do you ever talk to whoever handles business development? You ever hear them say the backlog is feast-or-famine because everything is reactive?'),
  ],
  'Monitor': [
    dict(title='Owner / President',
         pains=['Homeowners and builders in their county pulled permits this week — roofs, pools, HVAC — and they find out when the competitor\u2019s truck is already in the driveway.',
                'No steady source of new residential work between the big jobs.'],
         ask='Do you ever talk to the owner? You ever hear them say they wish they saw the permits being pulled in their counties every week?'),
    dict(title='Sales / Business Development',
         pains=['Chasing work after the yard signs go up instead of when the permit was filed.',
                'Territory coverage is driving around, not data.'],
         ask='Do you ever talk to their sales lead? You ever hear them frustrated that they hear about jobs after somebody else has already been out there?'),
  ],
 },
 'susan': {
  'Wire': [
    dict(title='Director of Preconstruction',
         pains=['Needs projects at the planning stage to build owner relationships before the RFP drops — right now they show up with everyone else.',
                'Pursuit list is built from trade-show conversations, not data.'],
         ask='Do you ever talk to your precon director? You ever hear them say they wish they were in front of owners before the RFP goes out?'),
    dict(title='Business Development Director',
         pains=['No reliable list of developers and owners who are actively planning work in their regions.',
                'Wins depend on repeat clients; new-owner outreach is thin.'],
         ask='Do you ever talk to whoever runs business development? You ever hear them frustrated about finding owners who are actually planning something?'),
    dict(title='Regional VP / Operations',
         pains=['Backlog visibility stops at 6 months; staffing decisions need 12\u201318 months of forward view.'],
         ask='Do you ever talk to the regional VP? You ever hear them worry about what the backlog looks like a year out?'),
  ],
  'Monitor': [
    dict(title='Chief Estimator / Business Development',
         pains=['Commercial permits show who is actually breaking ground — real, funded work with names attached — and nobody on the team watches them.',
                'They already pay for planning-stage leads; permits are the confirmation that a job is real.'],
         ask='Do you ever talk to your chief estimator? You ever hear them wish they knew which projects in their market actually broke ground this month?'),
    dict(title='Market / Regional Leader',
         pains=['Deciding where to open an office or add staff without seeing where permit volume is growing.'],
         ask='Do you ever talk to whoever makes the market decisions? You ever hear them debate where to grow next without real permit numbers?'),
  ],
 },
 'nicole': {
  'Wire': [
    dict(title='Market Research / Strategy',
         pains=['Feasibility studies and market sizing get built from scattered sources instead of a single feed of planned projects.',
                'Leadership wants to know what\u2019s being built where, and the answer takes weeks to assemble.'],
         ask='Do you ever talk to whoever runs market research or strategy? You ever hear them complain about how long it takes to answer \u201cwhat\u2019s being built where\u201d?'),
    dict(title='Site Selection / Network Planning',
         pains=['New construction is where demand shows up next — new subdivisions, new commercial corridors — and they\u2019re finding out after the fact.',
                'Build-out planning runs on old data while the market moves.'],
         ask='Do you ever talk to the network planning or site selection team? You ever hear them say they find out about new development after it\u2019s already built?'),
    dict(title='Business Development (engineers & consultants)',
         pains=['Their services get bought at the design stage, and they hear about projects once the design team is already picked.'],
         ask='Do you ever talk to their business development lead? You ever hear them frustrated that they hear about projects after the design team is set?'),
  ],
  'Monitor': [
    dict(title='Data / Analytics Team',
         pains=['A weekly permit feed is a dataset their product or models could run on, and they\u2019re building around the gap.',
                'Housing-start signal by market, without waiting for quarterly releases.'],
         ask='Do you ever talk to the data or analytics team? You ever hear them wish they had permit-level data feeding their models?'),
    dict(title='Analyst / Research Lead',
         pains=['Tracking construction activity by market by hand, county by county.'],
         ask='Do you ever talk to their research lead? You ever hear them complain about pulling county permit data by hand?'),
  ],
 },
}

# The intro ask — the exact flow from Dan's coaching. Placeholders in brackets.
ASK_SCRIPT = (
    "Do you ever talk to [name] over in [their team]?\n\n"
    "You ever hear them talking about [a pain they\u2019d recognize]?\n\n"
    "I suppose you\u2019d want to make an intro, would you?\n\n"
    "Do me a favor \u2014 talk to them. Tell them about your experience with us. "
    "Ask if they\u2019re open to an intro. If not, no worries, don\u2019t bother them. "
    "But if they are, send me a one-line email intro: \u201c[Name], meet [You]. [You], meet [Name].\u201d "
    "I\u2019ll take it from there."
)

ASK_STEPS = [
    ('Get a meeting with your current contact',
     'Renewal, check-in, a question about how they\u2019re using the product \u2014 any reason works. Confirm they\u2019re happy before you ask for anything.'),
    ('Name the person or the role',
     '\u201cDo you ever talk to Stan over in construction?\u201d If you don\u2019t have a name, name the role \u2014 the titles for each product are on your Who to Ask For page.'),
    ('Tie it to a pain they\u2019d recognize',
     '\u201cYou ever hear him talking about slow builds and things going over budget?\u201d Use the pain listed under that title, in your own words.'),
    ('Make the ask',
     '\u201cI suppose you\u2019d want to make an intro, would you?\u201d Then stop talking.'),
    ('Make it easy',
     'Ask them to talk to the person first and check if they\u2019re open to it. If not \u2014 no worries, don\u2019t bother them. If yes: one-line email intro. You take it from there.'),
]

NO_RELATIONSHIP_NOTE = (
    'No relationship at the account yet? Skip steps 1\u20132 and go straight at the title: '
    'open your call or message with the pain from their card, in one sentence, then ask for the meeting. '
    'Two sentences, then stop.'
)

# ============================================================
# DATA
# ============================================================

def norm_icp(v):
    if not v: return ''
    return v.replace('ICP', 'ICP ').replace('  ', ' ').strip()

def load(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    out = {}
    for rep in REPS:
        ws = wb[rep['sheet']]
        rows = []
        for row in ws.iter_rows(min_row=3, values_only=True):
            if not row[0]:
                continue
            if rep['has_segment_col']:
                company, _seg, _rep, icp, size, typ, arr, score = row[0:8]
                prods = row[8:13]
            else:
                company, _rep, icp, size, typ, arr, score = row[0:7]
                prods = row[7:12]
            owned = [p for p, v in zip(PRODUCTS, prods) if v == '\u2713']
            rows.append(dict(company=str(company).strip(), icp=norm_icp(icp), size=size or '',
                             arr=float(arr or 0), score=float(score or 0), owned=owned))
        out[rep['key']] = rows
    return out


def pick_accounts(rows, default_reco):
    """Primary: owns exactly Wire or Monitor -> recommend the sibling.
       Secondary: highest-score accounts on other products -> segment default."""
    primary, secondary = [], []
    for r in sorted(rows, key=lambda r: (-r['score'], -r['arr'])):
        o = set(r['owned'])
        if o == {'Wire'}:
            r2 = dict(r); r2['reco'] = 'Monitor'; primary.append(r2)
        elif o == {'Monitor'}:
            r2 = dict(r); r2['reco'] = 'Wire'; primary.append(r2)
        elif o and 'Wire' not in o and 'Monitor' not in o:
            r2 = dict(r); r2['reco'] = default_reco; secondary.append(r2)
    return primary[:PRIMARY_LIST_SIZE], secondary[:SECONDARY_LIST_SIZE]


# ============================================================
# HTML
# ============================================================

def esc(s):
    return html.escape(str(s), quote=True)

def money(v):
    return '${:,.0f}'.format(v)

BASE_CSS = """
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;
 background:#f6f7f9;color:#1a202c;line-height:1.5;-webkit-font-smoothing:antialiased}
a{color:inherit;text-decoration:none}
.wrap{max-width:1180px;margin:0 auto;padding:40px 24px 72px}
.eyebrow{font-size:13px;font-weight:500;letter-spacing:.06em;text-transform:uppercase;color:#8a94a6}
.page-title{font-size:22px;font-weight:500;color:#3d4759;margin-top:4px}
.tiles{display:grid;gap:20px;margin-top:34px}
.tile{display:flex;flex-direction:column;justify-content:center;align-items:center;text-align:center;
 border-radius:22px;min-height:440px;padding:36px 24px;color:#fff;cursor:pointer;
 transition:transform .15s ease,box-shadow .15s ease}
.tile:hover{transform:translateY(-4px)}
.tile .who{font-size:15px;font-weight:500;opacity:.85;margin-bottom:10px}
.tile .what{font-size:34px;font-weight:700;line-height:1.15}
.sec-head{border-radius:18px;color:#fff;padding:26px 30px;margin-bottom:26px}
.sec-head .who{font-size:14px;font-weight:500;opacity:.85}
.sec-head .what{font-size:27px;font-weight:700;margin-top:2px}
.backlink{display:inline-block;font-size:14px;font-weight:500;color:#5b6577;margin-bottom:16px}
.backlink:hover{color:#1a202c}
.card{background:#fff;border-radius:16px;padding:0;margin-bottom:12px;overflow:hidden;
 box-shadow:0 1px 3px rgba(20,30,60,.06)}
.acct-row{display:flex;align-items:center;gap:16px;padding:18px 20px;cursor:pointer}
.acct-main{flex:1;min-width:0}
.acct-name{font-size:16.5px;font-weight:600}
.acct-sub{font-size:13px;color:#8a94a6;margin-top:2px}
.acct-sub .sep{display:inline-block;width:14px}
.chips{display:flex;align-items:center;gap:8px;flex-shrink:0}
.chip{font-size:12.5px;font-weight:600;padding:5px 11px;border-radius:999px;white-space:nowrap}
.chip.owned{background:#eef1f5;color:#5b6577}
.chip.next{color:#fff}
.arrow{color:#b6bdc9;font-size:15px}
.chev{color:#b6bdc9;transition:transform .2s;flex-shrink:0}
.card.open .chev{transform:rotate(90deg)}
.acct-detail{display:none;padding:4px 20px 20px;border-top:1px solid #f0f2f5}
.card.open .acct-detail{display:block}
.detail-label{font-size:13px;font-weight:600;letter-spacing:.04em;text-transform:uppercase;
 color:#8a94a6;margin:16px 0 10px}
.persona{margin-bottom:14px}
.persona .t{font-size:15px;font-weight:600}
.persona ul{margin:6px 0 0 18px}
.persona li{font-size:14px;color:#3d4759;margin-bottom:4px}
.saybox{background:#f6f7f9;border-radius:12px;padding:14px 16px;margin-top:6px;position:relative}
.saybox p{font-size:14px;color:#2a3242;font-style:italic;padding-right:70px;white-space:pre-line}
.copybtn{position:absolute;top:10px;right:10px;font-size:12px;font-weight:600;border:none;
 background:#fff;color:#5b6577;padding:6px 12px;border-radius:8px;cursor:pointer;
 box-shadow:0 1px 2px rgba(20,30,60,.12)}
.copybtn:hover{color:#1a202c}
.askcheck{display:flex;align-items:center;gap:8px;flex-shrink:0}
.askcheck input{width:19px;height:19px;cursor:pointer;accent-color:#1a202c}
.card.done .acct-name{text-decoration:line-through;color:#8a94a6}
.card.done{opacity:.62}
.progress{background:#fff;border-radius:14px;padding:16px 20px;margin-bottom:18px;
 box-shadow:0 1px 3px rgba(20,30,60,.06)}
.progress .lbl{font-size:13.5px;font-weight:600;color:#3d4759;margin-bottom:8px}
.bar{height:8px;background:#eef1f5;border-radius:999px;overflow:hidden}
.bar>div{height:100%;border-radius:999px;width:0;transition:width .3s}
.callout{border-radius:16px;padding:0;margin:22px 0;overflow:hidden;cursor:pointer}
.callout .co-head{display:flex;align-items:center;gap:12px;padding:16px 20px;font-size:15px;font-weight:600}
.callout .co-body{display:none;padding:2px 20px 18px}
.callout.open .co-body{display:block}
.co-body .row{margin-bottom:10px;font-size:14px}
.co-body .row b{display:block;font-size:14.5px}
.subhead{font-size:15px;font-weight:600;letter-spacing:.03em;color:#3d4759;margin:30px 0 12px}
.p-card{background:#fff;border-radius:16px;margin-bottom:12px;overflow:hidden;
 box-shadow:0 1px 3px rgba(20,30,60,.06)}
.p-row{display:flex;align-items:center;gap:14px;padding:17px 20px;cursor:pointer}
.p-row .t{flex:1;font-size:15.5px;font-weight:600}
.p-body{display:none;padding:0 20px 18px;border-top:1px solid #f0f2f5}
.p-card.open .p-body{display:block}
.p-card.open .chev{transform:rotate(90deg)}
.step{background:#fff;border-radius:16px;padding:20px 22px;margin-bottom:12px;display:flex;gap:16px;
 box-shadow:0 1px 3px rgba(20,30,60,.06)}
.step .n{width:34px;height:34px;border-radius:10px;color:#fff;display:flex;align-items:center;
 justify-content:center;font-weight:700;font-size:15px;flex-shrink:0}
.step .t{font-size:15.5px;font-weight:600}
.step .d{font-size:14px;color:#3d4759;margin-top:3px}
.dl{background:#fff;border-radius:16px;padding:18px 20px;margin-top:26px;display:flex;
 align-items:center;gap:16px;box-shadow:0 1px 3px rgba(20,30,60,.06)}
.dl .ic{width:44px;height:44px;border-radius:12px;display:flex;align-items:center;justify-content:center;flex-shrink:0}
.dl .fn{font-size:15px;font-weight:600}
.dl .fd{font-size:13px;color:#8a94a6;margin-top:1px}
.dl a.btn{margin-left:auto;font-size:13.5px;font-weight:600;color:#fff;padding:10px 18px;border-radius:10px;flex-shrink:0}
.view{display:none}
.view.active{display:block}
.note{background:#fff;border-radius:14px;padding:16px 20px;margin-top:20px;font-size:14px;color:#3d4759;
 box-shadow:0 1px 3px rgba(20,30,60,.06)}
@media(min-width:900px){.tiles.n4{grid-template-columns:repeat(4,1fr)}.tiles.n3{grid-template-columns:repeat(3,1fr)}}
@media(min-width:560px) and (max-width:899px){.tiles.n4{grid-template-columns:repeat(2,1fr)}.tiles.n3{grid-template-columns:repeat(3,1fr)}.tile{min-height:340px}.tile .what{font-size:27px}}
@media(max-width:559px){.tile{min-height:220px}.tile .what{font-size:24px}
 .acct-row{flex-wrap:wrap}.chips{width:100%;padding-left:0}}
svg.icon{width:22px;height:22px;stroke:currentColor;fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
"""

JS = """
function toggle(el){el.classList.toggle('open')}
function copyText(btn,id){
  var t=document.getElementById(id).innerText;
  (navigator.clipboard?navigator.clipboard.writeText(t):Promise.reject()).then(function(){
    btn.textContent='Copied';setTimeout(function(){btn.textContent='Copy'},1500);
  }).catch(function(){
    var ta=document.createElement('textarea');ta.value=t;document.body.appendChild(ta);
    ta.select();try{document.execCommand('copy');btn.textContent='Copied';
    setTimeout(function(){btn.textContent='Copy'},1500);}catch(e){}document.body.removeChild(ta);
  });
}
var LS_KEY='__LSKEY__';
function loadState(){try{return JSON.parse(localStorage.getItem(LS_KEY))||{}}catch(e){return{}}}
function saveState(s){try{localStorage.setItem(LS_KEY,JSON.stringify(s))}catch(e){}}
function markAsked(cb,id){
  var s=loadState();s[id]=cb.checked;saveState(s);
  cb.closest('.card').classList.toggle('done',cb.checked);updateProgress();
}
function updateProgress(){
  document.querySelectorAll('.progress').forEach(function(pr){
    var scope=pr.getAttribute('data-scope');
    var cards=document.querySelectorAll('.card[data-scope="'+scope+'"]');
    var done=0;cards.forEach(function(c){if(c.classList.contains('done'))done++});
    pr.querySelector('.lbl').textContent=done+' of '+cards.length+' intros requested';
    pr.querySelector('.bar>div').style.width=(cards.length?100*done/cards.length:0)+'%';
  });
}
function initState(){
  var s=loadState();
  document.querySelectorAll('.card[data-id]').forEach(function(c){
    var id=c.getAttribute('data-id');
    if(s[id]){c.classList.add('done');var cb=c.querySelector('.askcheck input');if(cb)cb.checked=true}
  });
  updateProgress();
}
function route(){
  var h=(location.hash||'#home').substring(1);
  document.querySelectorAll('.view').forEach(function(v){
    v.classList.toggle('active',v.id==='view-'+h);
  });
  window.scrollTo(0,0);
}
window.addEventListener('hashchange',route);
document.addEventListener('DOMContentLoaded',function(){route();initState()});
"""

DOWNLOAD_ICON = '<svg class="icon" viewBox="0 0 24 24"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>'
EYE_ICON = '<svg class="icon" viewBox="0 0 24 24"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>'
CHEV = '<svg class="icon chev" viewBox="0 0 24 24" style="width:18px;height:18px"><polyline points="9 18 15 12 9 6"/></svg>'


def grad_css(g):
    return f'background:linear-gradient(135deg,{g[0]},{g[1]});box-shadow:0 10px 28px -10px {g[0]}99'


def page(title, body, ls_key):
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(title)}</title>
<style>{BASE_CSS}</style></head>
<body><div class="wrap">{body}</div>
<script>{JS.replace('__LSKEY__', ls_key)}</script></body></html>"""


def build_index():
    tiles = ''
    for rep in REPS:
        tiles += f"""<a class="tile" style="{grad_css(rep['grad'])}" href="reps/{rep['key']}.html">
<div class="who">{esc(rep['name'])}</div><div class="what">{esc(rep['segment'])}</div></a>"""
    body = f"""<div class="eyebrow">Hubexo Key Accounts</div>
<div class="page-title">Cross-Sell Intro Tool</div>
<div class="tiles n4">{tiles}</div>"""
    return page('Key Accounts \u2014 Cross-Sell Intro Tool', body, 'hubexo-xsell-index')


def decoder_callout(g):
    rows = ''.join(f'<div class="row"><b>{esc(n)}</b>{esc(d)}</div>' for n, d in PRODUCT_DECODER)
    return f"""<div class="callout" style="background:{g[0]}14;border:1.5px solid {g[0]}55" onclick="toggle(this)">
<div class="co-head" style="color:{g[1]}">{EYE_ICON} What each product does \u2014 open this, it\u2019s worth a look {CHEV}</div>
<div class="co-body">{rows}</div></div>"""


def account_card(r, rep, idx, first):
    g = rep['section_grads'][0]
    reco = r['reco']
    personas = PERSONAS[rep['key']].get(reco, [])
    aid = f"{rep['key']}-{idx}"
    sub_bits = [r['icp']]
    if r['size']:
        sub_bits.append(r['size'])
    sub = '<span class="sep"></span>'.join(esc(b) for b in sub_bits if b)
    owned = ' '.join(f'<span class="chip owned">{esc(PRODUCT_LABELS[o])}</span>' for o in r['owned'])
    pblocks = ''
    for p in personas:
        lis = ''.join(f'<li>{esc(x)}</li>' for x in p['pains'])
        pblocks += f'<div class="persona"><div class="t">{esc(p["title"])}</div><ul>{lis}</ul></div>'
    say_id = f'say-{aid}'
    say = personas[0]['ask'] if personas else ''
    detail = f"""<div class="detail-label">Current spend</div>
<div style="font-size:15px;font-weight:600">{money(r['arr'])}</div>
<div class="detail-label">Ask your contact for an intro to</div>
{pblocks}
<div class="detail-label">Open the ask like this</div>
<div class="saybox"><p id="{say_id}">{esc(say)}</p>
<button class="copybtn" onclick="event.stopPropagation();copyText(this,'{say_id}')">Copy</button></div>"""
    return f"""<div class="card{' open' if first else ''}" data-id="{aid}" data-scope="{rep['key']}">
<div class="acct-row" onclick="toggle(this.parentNode)">
<div class="acct-main"><div class="acct-name">{esc(r['company'])}</div>
<div class="acct-sub">{sub}</div></div>
<div class="chips">{owned}<span class="arrow">\u2192</span>
<span class="chip next" style="background:{g[0]}">{esc(PRODUCT_LABELS[reco])}</span></div>
<label class="askcheck" onclick="event.stopPropagation()" title="Intro requested">
<input type="checkbox" onchange="markAsked(this,'{aid}')"></label>
{CHEV}</div>
<div class="acct-detail">{detail}</div></div>"""


def build_rep(rep, rows):
    g0, g1, g2 = rep['section_grads']
    primary, secondary = pick_accounts(rows, rep['default_reco'])
    first_name = rep['name'].split()[0]

    # ---- home / chooser
    home = f"""<div class="view" id="view-home">
<div class="eyebrow">{esc(rep['name'])}</div>
<div class="page-title">{esc(rep['segment'])}</div>
<div class="tiles n3">
<a class="tile" style="{grad_css(g0)}" href="#accounts"><div class="who">{esc(first_name)}</div><div class="what">Top Cross-Sell Accounts</div></a>
<a class="tile" style="{grad_css(g1)}" href="#people"><div class="who">{esc(first_name)}</div><div class="what">Who to Ask For</div></a>
<a class="tile" style="{grad_css(g2)}" href="#ask"><div class="who">{esc(first_name)}</div><div class="what">The Intro Ask</div></a>
</div></div>"""

    # ---- accounts view
    cards = ''
    for i, r in enumerate(primary):
        cards += account_card(r, rep, i, first=(i == 0))
    sec_cards = ''
    for i, r in enumerate(secondary):
        sec_cards += account_card(r, rep, 100 + i, first=False)
    accounts = f"""<div class="view" id="view-accounts">
<a class="backlink" href="#home">\u2190 {esc(first_name)}\u2019s pages</a>
<div class="sec-head" style="{grad_css(g0)}"><div class="who">{esc(rep['name'])}</div>
<div class="what">Top Cross-Sell Accounts</div></div>
<div class="progress" data-scope="{rep['key']}"><div class="lbl"></div>
<div class="bar"><div style="background:{g0[0]}"></div></div></div>
{decoder_callout(g0)}
<div class="subhead">They own one of the two focus products \u2014 sell them the other</div>
{cards}
<div class="subhead">On other products \u2014 open the {esc(PRODUCT_LABELS[rep['default_reco']])} conversation</div>
{sec_cards}
<div class="dl"><div class="ic" style="background:{g0[0]}22;color:{g0[1]}">{DOWNLOAD_ICON}</div>
<div><div class="fn">Cross-Sell_Opportunity_Analysis.xlsx</div>
<div class="fd">Your full account list \u2014 every account, product, and priority score</div></div>
<a class="btn" style="background:{g0[0]}" href="../assets/Cross-Sell_Opportunity_Analysis.xlsx" download>Download</a></div>
</div>"""

    # ---- people view
    people_blocks = ''
    for prod in ['Wire', 'Monitor']:
        plist = PERSONAS[rep['key']].get(prod, [])
        if not plist:
            continue
        people_blocks += f'<div class="subhead">{esc(PRODUCT_LABELS[prod])} \u2014 who buys it</div>'
        for j, p in enumerate(plist):
            lis = ''.join(f'<li>{esc(x)}</li>' for x in p['pains'])
            sid = f'psay-{rep["key"]}-{prod}-{j}'
            people_blocks += f"""<div class="p-card"><div class="p-row" onclick="toggle(this.parentNode)">
<div class="t">{esc(p['title'])}</div>
<span class="chip next" style="background:{g1[0]}">{esc(PRODUCT_LABELS[prod])}</span>{CHEV}</div>
<div class="p-body"><div class="detail-label">What hurts</div><ul style="margin-left:18px">{lis}</ul>
<div class="detail-label">Open the ask like this</div>
<div class="saybox"><p id="{sid}">{esc(p['ask'])}</p>
<button class="copybtn" onclick="event.stopPropagation();copyText(this,'{sid}')">Copy</button></div>
</div></div>"""
    people = f"""<div class="view" id="view-people">
<a class="backlink" href="#home">\u2190 {esc(first_name)}\u2019s pages</a>
<div class="sec-head" style="{grad_css(g1)}"><div class="who">{esc(rep['name'])}</div>
<div class="what">Who to Ask For</div></div>
{decoder_callout(g1)}
{people_blocks}</div>"""

    # ---- ask view
    steps = ''
    for i, (t, d) in enumerate(ASK_STEPS, 1):
        steps += f"""<div class="step"><div class="n" style="background:{g2[0]}">{i}</div>
<div><div class="t">{esc(t)}</div><div class="d">{esc(d)}</div></div></div>"""
    ask = f"""<div class="view" id="view-ask">
<a class="backlink" href="#home">\u2190 {esc(first_name)}\u2019s pages</a>
<div class="sec-head" style="{grad_css(g2)}"><div class="who">{esc(rep['name'])}</div>
<div class="what">The Intro Ask</div></div>
{steps}
<div class="subhead">The whole ask, word for word</div>
<div class="saybox" style="background:#fff;box-shadow:0 1px 3px rgba(20,30,60,.06)">
<p id="fullask-{rep['key']}">{esc(ASK_SCRIPT)}</p>
<button class="copybtn" style="background:#f6f7f9" onclick="copyText(this,'fullask-{rep['key']}')">Copy</button></div>
<div class="note">{esc(NO_RELATIONSHIP_NOTE)}</div>
</div>"""

    body = home + accounts + people + ask
    return page(f"{rep['name']} \u2014 Cross-Sell", body, f'hubexo-xsell-{rep["key"]}')


def main():
    xlsx = sys.argv[1] if len(sys.argv) > 1 else 'assets/Cross-Sell_Opportunity_Analysis.xlsx'
    data = load(xlsx)
    with open('index.html', 'w') as f:
        f.write(build_index())
    for rep in REPS:
        with open(f"reps/{rep['key']}.html", 'w') as f:
            f.write(build_rep(rep, data[rep['key']]))
    print('Built index.html +', ', '.join(f"reps/{r['key']}.html" for r in REPS))


if __name__ == '__main__':
    main()
