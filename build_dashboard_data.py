#!/usr/bin/env python3
"""Build the inlined data object for the Interview Intelligence dashboard.

Reads the three source files, applies the validated full-time pipeline, the
extended deterministic bucket classifier, round parsing, quarterly trend with a
consistency-based direction label, and per-bucket example questions. Runs
self-check assertions and writes interview-intelligence.html (single file).

Run:  python3 build_dashboard_data.py
"""
import pandas as pd, numpy as np, re, json, os, sys
import warnings; warnings.filterwarnings('ignore')

SRC = os.path.expanduser('~/Downloads')
XLSX = os.path.join(SRC, 'Scaler Interview Experiences Acad X DSML 2025 (2).xlsx')
CO   = os.path.join(SRC, 'CO Internal Applications 2025 (2).csv')
HERE = os.path.dirname(os.path.abspath(__file__))

VOLUME_CUT = {'Academy': 180, 'DSML': 100, 'DevOps': 45, 'AIML': 9}
CLEAR_CUT = 40                 # horizontal quadrant line (%)
MIN_N, MIN_INTERVIEWS = 30, 8  # thin-data guardrail
DATA_MAX = '2026-06-16'

# ---------------------------------------------------------------- classifier
def has(s, p): return bool(re.search(p, s))

def classify(prog, s):
    if prog == 'Academy':
        if has(s, r'spring|springboot|@autowired|dependency injection|\bbean\b'): return 'Java · Spring Boot'
        if has(s, r'multithread|concurren|\bthread|synchroniz|executor|deadlock|volatile'): return 'Java · Concurrency'
        if has(s, r'stream api|stream\(\)|\.collect|\blambda|functional interface|java 8'): return 'Java · Streams/Java8'
        if has(s, r'hashmap|hashset|arraylist|collection|comparator|equals.*hashcode'): return 'Java · Collections'
        if has(s, r'\bjvm\b|garbage collect|\bheap\b|class loader|exception|\bfinal\b|\bstatic\b|abstract|interface|polymorph|inherit|encapsul|\boops?\b|\bjava\b'): return 'Java/OOP core'
        if has(s, r'event loop|closure|hoist|promise|async ?await|prototype|settimeout|this keyword|var let const|debounce|throttle'): return 'JS fundamentals'
        if has(s, r'\breact|usestate|useeffect|\bhook|redux|\bjsx|virtual dom|component|\bprops\b|context api'): return 'React / state mgmt'
        if has(s, r'\bhtml|\bcss|flex|grid|responsive|tailwind|bootstrap|styling|layout'): return 'Frontend / HTML-CSS'
        if has(s, r'build a|develop a|design and develop|implement a|create a|assignment|todo app|crud app|application using'): return 'Build-a-feature take-home'
        if has(s, r'\bapi\b|\brest|graphql|fetch|axios|endpoint|http method|\bcors\b|status code'): return 'API integration'
        if has(s, r'\bnode|express|backend|server side|middleware'): return 'Node/backend'
        if has(s, r'\bauth|\bjwt|oauth|session|\blogin|\btoken|\brbac|cookie'): return 'Auth / security'
        if has(s, r'system design|high.?level design|\bhld\b|scalab|load balanc|caching|microservice|distributed|message queue|kafka'): return 'System design (HLD)'
        if has(s, r'low.?level design|\blld\b|design pattern|class diagram|solid principle'): return 'Low-level design'
        if has(s, r'test case|test engineer|\bqa\b|selenium|test automation|testing scenario|test plan|test strateg'): return 'Testing / QA'
        if has(s, r'\bspark|hadoop|\betl\b|data pipeline|data model|tb or pb|petabyte|\bairflow|data warehouse|\bkafka\b'): return 'Data Engineering'
        if has(s, r'\bsql\b|\bjoin|\bquery|\bindex|normaliz|database design|\bschema|\bdbms\b|transaction|\bacid\b|n\+1'): return 'SQL / databases'
        if has(s, r'dynamic programming|\bdp\b|recursion|backtrack|memoiz'): return 'DSA · DP/Recursion'
        if has(s, r'linked list|\btree|\bgraph|\bheap\b|\btrie|\bbst\b|traversal'): return 'DSA · Trees/Graphs/LL'
        if has(s, r'\barray|\bstring|two pointer|sliding window|sorting|searching|\bstack\b|\bqueue\b|hashing|pattern|palindrome'): return 'DSA · Arrays/Strings'
        if has(s, r'\bdsa\b|time complexity|big o|algorithm'): return 'DSA · general'
        if has(s, r'guesstimate|how many .*(fit|in a|can you)|estimate the number|tennis ball|\bcandle'): return 'Aptitude/Guesstimate'
        if has(s, r'\bpython\b|\btuple|list comprehension| is and ==|\bgil\b|decorator|dunder|\bpip\b'): return 'Python (language)'
        if has(s, r'javascript|\bjs\b|weak reference|array method|\bdom\b'): return 'JS fundamentals'
        if has(s, r'behavioral|managerial|tell me about|why .*company|strength|weakness|conflict|teamwork|hr round'): return 'Behavioral / HR'
        if has(s, r'project|resume|work experience|internship|portfolio'): return 'Projects / Resume'
        if has(s, r'devops|docker|kubernet|\baws\b|ci.?cd|jenkins|cloud'): return 'DevOps/Cloud (in SWE)'
        return 'Other / mixed'
    if prog == 'DSML':
        if has(s, r'\brag\b|retrieval augmented|vector (db|store|database)|embedding|\bchunk|reranker|bm25|cross.?encoder'): return 'GenAI · RAG'
        if has(s, r'fine.?tun|\blora\b|\bpeft|quantiz|\brlhf|distill'): return 'GenAI · Fine-tuning'
        if has(s, r'\bagent|langchain|langgraph|tool calling|\bmcp\b|function calling'): return 'GenAI · Agents/LangChain'
        if has(s, r'\bllm\b|prompt|transformer|attention|\bgpt|\btoken|hallucinat|temperature|context window'): return 'GenAI · LLM concepts'
        if has(s, r'\bspark|databricks|\bscd\b|slowly changing|\betl\b|data warehouse|\bairflow|\bkafka|web scrap|schema (at runtime|design)|data pipeline|\bhadoop'): return 'Data Engineering'
        if has(s, r'window function|over\(|partition by|rank\(\)|row_number|\blead\b|\blag\b'): return 'SQL · Window functions'
        if has(s, r'\bjoin|inner join|left join|self join'): return 'SQL · Joins'
        if has(s, r'group by|aggregate|having|count\(|sum\(|avg\(|subquer|\bcte\b|union all|\bunion\b|average salary|distinct'): return 'SQL · Aggregation/Subqueries'
        if has(s, r'\bsql\b|\bquery|\bdbms\b|database|\btable|primary key|order by|where clause'): return 'SQL · general'
        if has(s, r'precision|recall|\bf1\b|\broc\b|\bauc\b|confusion matrix|evaluation metric|overfit|underfit|bias.?varianc|cross valid|threshold|train.?test split|correlation'): return 'ML · Model evaluation'
        if has(s, r'regression|classification|decision tree|random forest|xgboost|gradient boost|\bsvm\b|\bknn\b|naive bayes|clustering|kmeans|supervised|unsupervised'): return 'ML · Algorithms'
        if has(s, r'neural net|deep learn|\bcnn\b|\brnn\b|\blstm\b|backprop|activation function|gradient descent'): return 'ML · Deep learning'
        if has(s, r'feature engineer|\beda\b|outlier|missing value|data clean|normaliz|scaling|encoding'): return 'ML · EDA/Feature eng'
        if has(s, r'mlops|deployment|model serving|model monitoring|drift'): return 'MLOps / deployment'
        if has(s, r'pandas|numpy|dataframe|groupby|merge\('): return 'Python · Pandas/coding'
        if has(s, r'tableau|power ?bi|\bexcel\b|dashboard|\bpivot|visuali|matplotlib|seaborn|\bchart'): return 'BI / Visualization'
        if has(s, r'case study|business problem|\bmetric|\bfunnel|a/b test|product sense|root cause|stakeholder'): return 'Analytics case study'
        if has(s, r'probability|statistic|hypothesis|p.?value|distribution|\bbayes|linear algebra|calculus|\bmatrix'): return 'Stats / Maths for ML'
        if has(s, r'\btrain .*(pole|platform|metre|meter|speed)|km/?h|shopkeeper|profit (and|&|/) ?loss|cost price|work and time|pipes and cistern|boats? and stream|\bguesstimate|how many .*(fit|in a|balls)|coded as|next (number|sequence|term)|in (this )?pattern|fahrenheit|celsius|data interpretation|number game|odd one out|seating arrangement|average speed|blood relation'): return 'Aptitude/Quant'
        if has(s, r'write a (function|program|code)|given an? (array|list|string|set|series|code)|return an? (array|list)|implement|find the (index|duplicate|missing|pair)|reverse a|two pointer|sliding window|predict the output|output of|code snippet'): return 'Coding/DSA'
        if has(s, r'context manager|decorator|generator|list, a set|list,? a? ?dictionary|lambda function|try.*except|global interpreter|\bgil\b|\bpython\b'): return 'Python (language)'
        if has(s, r'behavioral|managerial|tell me about|introduce|self introduction|conflict|future goal|career goal|daily (activity|routine)|walk me through your day|competitor|why (do you want|are you (interested|interested in)|this|our)|disagree|strength|weakness|challenge.*(company|faced)|responsibilit|what do you know about|previous (company|role)'): return 'Behavioral / HR'
        if has(s, r'project|resume|work experience|portfolio|assignment submission|explain (the|your) (logic|approach|assignment|solution)'): return 'Projects / Resume'
        return 'Other / mixed'
    if prog == 'DevOps':
        if has(s, r'kubernet|\bk8s\b|\bpod\b|deployment|\bhelm|kubectl|namespace'): return 'Kubernetes'
        if has(s, r'docker|container|\bimage|dockerfile|registry'): return 'Docker / containers'
        if has(s, r'ci.?cd|jenkins|\bpipeline|github action|gitlab|\bargo|build automat'): return 'CI/CD'
        if has(s, r'terraform|ansible|infrastructure as code|\biac\b|cloudformation|pulumi'): return 'IaC (Terraform/Ansible)'
        if has(s, r'\baws\b|\bs3\b|\bec2\b|\bvpc\b|lambda|cloudfront|azure|\bgcp\b|cloud'): return 'Cloud / AWS'
        if has(s, r'security|hardening|secret|\bvault|vulnerab|firewall|\biam\b|encryption|devsecops'): return 'Security / hardening'
        if has(s, r'linux|\bbash|shell script|\bos\b|operating system|file permission|systemd|\bcron'): return 'Linux / OS / scripting'
        if has(s, r'network|\btcp|\bdns\b|\bip\b|subnet|load balanc|\bhttp|\bosi\b'): return 'Networking'
        if has(s, r'monitor|prometheus|grafana|logging|observab|\balert'): return 'Monitoring / observability'
        if has(s, r'python|\bdsa\b|coding|programming'): return 'Coding / Python'
        if has(s, r'project|resume|behavioral|experience'): return 'Projects / Behavioral'
        return 'Other / mixed'
    if prog == 'AIML':
        if has(s, r'\brag\b|vector|embedding|bm25|retriev|langchain|langgraph'): return 'GenAI · RAG/coding'
        if has(s, r'fine.?tun|\blora|llmops|quantiz'): return 'GenAI · Fine-tuning/LLMOps'
        if has(s, r'attention|encoder|decoder|transformer|neural|deep learn|calibrat'): return 'Deep learning theory'
        if has(s, r'precision|recall|\bf1\b|\bmetric|threshold|overfit|evaluation'): return 'ML · Model evaluation'
        if has(s, r'system design|architecture|\bhld\b|pipeline'): return 'ML system design'
        if has(s, r'\bsql\b|\bcte\b|\bquery'): return 'SQL'
        if has(s, r'project|resume|experience'): return 'Projects / Resume'
        return 'Other / mixed'

# ---------------------------------------------------------------- load
def norm_status(s):
    s = str(s).strip().lower()
    if s in ('passed', 'cleared', 'offered', 'pass', 'clear', 'selected'): return 1
    if s in ('rejected', 'reject', 'fail', 'failed'): return 0
    return np.nan

def round_num(s):
    m = re.search(r'(R\d)', str(s)); return m.group(1) if m else None

def round_type(s):
    s = str(s).lower()
    if 'assignment' in s or 'assessment' in s: return 'Assignment/Assessment'
    if 'manageria' in s or 'behavior' in s or '- hr' in s or 'hr round' in s: return 'Managerial/HR'
    if 'technical' in s: return 'Technical'
    if 'introduct' in s or 'screening' in s or 'introductory' in s: return 'Screening/Intro'
    return 'Other'

def load():
    co = pd.read_csv(CO); co['job_profile_id'] = co['job_profile_id'].astype(str)
    rtmap = co.groupby('job_profile_id')['role_type'].agg(lambda s: s.mode().iloc[0]).to_dict()
    specs = {'Academy': ('Questions | Academy', 'Status', 'Round'),
             'DSML': ('Questions | DSML', 'Final Status', '# Round - Name'),
             'DevOps': ('Questions | DevOps', 'Status', '# Round - Name'),
             'AIML': ('Questions | AIML', 'Status', 'Round')}
    fr = []
    for prog, (sh, sc, rc) in specs.items():
        d = pd.read_excel(XLSX, sheet_name=sh).dropna(how='all')
        comp = d.get('Company', d.get('  Company'))
        jid = d['Job ID'].apply(lambda x: str(int(x)) if pd.notna(x) else np.nan)
        uid = d['User ID'].apply(lambda x: str(int(x)) if pd.notna(x) else np.nan) if 'User ID' in d.columns else np.nan
        blob = (d.get('Question (including Followups)').astype(str) + ' || ' +
                d.get('Related Topic').astype(str) + ' || ' + d.get('Related Module').astype(str)).str.lower()
        fr.append(pd.DataFrame({'program': prog, 'jobid': jid, 'userid': uid,
                                'company': comp, 'roundraw': d.get(rc).astype(str),
                                'q': d.get('Question (including Followups)').astype(str),
                                'date': pd.to_datetime(d.get('Date Added'), errors='coerce'),
                                'clear': d.get(sc).apply(norm_status), 'blob': blob}))
    q = pd.concat(fr, ignore_index=True)
    q['role_type'] = q['jobid'].map(rtmap)
    q['rnum'] = q['roundraw'].apply(round_num); q['rtype'] = q['roundraw'].apply(round_type)
    q['quarter'] = q['date'].dt.to_period('Q').astype(str)
    q['bucket'] = q.apply(lambda r: classify(r.program, r.blob), axis=1)
    ft = q[(q.role_type == 'Full Time') & q.clear.notna()].copy()
    return ft, co

# ---------------------------------------------------------------- trend label
QS = ['2025Q3', '2025Q4', '2026Q1', '2026Q2']
def trend_label(vals):
    v = [x for x in vals if x is not None]
    if len(v) < 2: return 'n/a'
    net = v[-1] - v[0]
    if len(v) == 2:   # 2-quarter series (DevOps): direction only, no volatility detection
        return 'rising' if net >= 2 else 'falling' if net <= -2 else 'flat'
    steps = [v[i+1] - v[i] for i in range(len(v)-1)]
    last = steps[-1]
    mid = v[1:-1]
    # a mid-quarter that exceeds/undershoots both endpoints by a clear margin = volatile
    if mid and (max(mid) - max(v[0], v[-1]) > 3 or min(v[0], v[-1]) - min(mid) > 3):
        return 'volatile'
    if abs(net) < 2: return 'flat'
    # only call a direction when the latest quarter agrees with it
    if net >= 2: return 'rising' if last >= -0.5 else 'volatile'
    if net <= -2: return 'falling' if last <= 0.5 else 'volatile'
    return 'flat'

# ---------------------------------------------------------------- examples
def clean_examples(sub, cap=6):
    seen, out = set(), []
    # noise filter: bare links / assignment-link stubs / too short
    cand = sub[~sub['q'].str.contains(r'assignment link|^\s*link\s*$|click here|^http', case=False, regex=True, na=False)]
    cand = cand[cand['q'].str.len() >= 20]
    # interleave a rejected-first ordering so failures are visible, then fill
    for _, r in pd.concat([cand[cand.clear == 0], cand[cand.clear == 1]]).iterrows():
        key = re.sub(r'\s+', ' ', str(r['q']).lower()).strip()[:80]
        if key in seen: continue
        seen.add(key)
        txt = re.sub(r'\s+', ' ', str(r['q'])).strip()
        out.append({'q': txt[:240] + ('…' if len(txt) > 240 else ''),
                    'outcome': 'cleared' if r['clear'] == 1 else 'rejected'})
        if len(out) >= cap: break
    return out

# ---------------------------------------------------------------- per program
def build_program(ft, prog):
    sub = ft[ft.program == prog]
    n_total = len(sub)
    overall_clear = round(sub['clear'].mean() * 100) if n_total else None
    companies = int(sub['company'].nunique())
    qtot = sub.groupby('quarter').size()
    buckets = []
    for b, g in sub.groupby('bucket'):
        if b == 'Other / mixed': continue
        vol = len(g); rej = int((g.clear == 0).sum())
        clr = round(g['clear'].mean() * 100)
        di = int(g.apply(lambda r: f"{r.jobid}|{r.userid}", axis=1).nunique())
        shares = [round(((sub[(sub.bucket == b) & (sub.quarter == qq)].shape[0]) /
                         qtot[qq] * 100), 1) if qq in qtot.index else None for qq in QS]
        rn = g['rnum'].dropna()
        roundPeak = rn.mode().iloc[0] if len(rn) else None
        depth = round(vol / di, 2) if di else None
        buckets.append({'name': b, 'volume': vol, 'clear_rate': clr, 'failed': rej,
                        'n': vol, 'distinctInterviews': di, 'depth': depth,
                        'lowSample': bool(vol < MIN_N or di < MIN_INTERVIEWS),
                        'trend': {'q': shares, 'label': trend_label(shares)},
                        'roundPeak': roundPeak,
                        'examples': clean_examples(g)})
    buckets.sort(key=lambda x: -x['failed'])
    # per-program cutoffs = median split over meaningful buckets (self-calibrating, not hand-picked)
    shown = [b for b in buckets if b['volume'] >= 20] or buckets
    med_vol = int(round(float(np.median([b['volume'] for b in shown])))) if shown else 50
    med_clr = int(round(float(np.median([b['clear_rate'] for b in shown])))) if shown else 40
    # rounds
    rr = sub[sub.rnum.notna()]
    by_num = {r: {'n': int(x.shape[0]), 'rej': round((1 - x.clear.mean()) * 100)}
              for r, x in rr.groupby('rnum') if r in ('R1', 'R2', 'R3', 'R4')}
    by_type = {t: {'n': int(x.shape[0]), 'rej': round((1 - x.clear.mean()) * 100)}
               for t, x in sub[sub.rtype != 'Other'].groupby('rtype')}
    return {'kpis': {'questions': n_total, 'clear': overall_clear, 'companies': companies,
                     'volumeCut': med_vol, 'clearCut': med_clr},
            'buckets': buckets, 'rounds': {'byNum': by_num, 'byType': by_type}}

def funnel(co, prog):
    c = co[(co['program'] == prog) & (co['role_type'] == 'Full Time')]
    if not len(c):  # some programs may label differently; fall back to contains
        c = co[(co['program'].str.contains(prog, case=False, na=False)) & (co['role_type'] == 'Full Time')]
    return {'applied': int(c['applications'].sum()), 'shortlisted': int(c['shortlisted'].sum()),
            'interviewed': int(c['interviewed'].sum()), 'offers': int(c['offers'].sum())}

# ---------------------------------------------------------------- main
def main():
    ft, co = load()
    progs = ['Academy', 'DSML', 'DevOps', 'AIML']
    data = {'meta': {'dataMax': DATA_MAX, 'clearCut': CLEAR_CUT,
                     'minN': MIN_N, 'minInterviews': MIN_INTERVIEWS,
                     'generated': 'refreshed by build_dashboard_data.py'},
            'programs': {}}
    for p in progs:
        d = build_program(ft, p)
        d['kpis']['funnel'] = funnel(co, p)
        d['dateRange'] = [str(ft[ft.program == p]['date'].min().date()),
                          str(ft[ft.program == p]['date'].max().date())]
        data['programs'][p] = d

    # -------- self-checks --------
    print('=== SELF-CHECK ===')
    exp = {'Academy': 5500, 'DSML': 2820, 'DevOps': 572, 'AIML': 17}
    for p in progs:
        sub = ft[ft.program == p]
        bsum = sum(b['volume'] for b in data['programs'][p]['buckets'])
        other = (sub.bucket == 'Other / mixed').sum()
        fails_ok = all(b['failed'] == int(ft[(ft.program == p) & (ft.bucket == b['name'])].pipe(lambda x: (x.clear == 0).sum()))
                       for b in data['programs'][p]['buckets'])
        print(f"  {p}: scored={len(sub)} (exp {exp[p]} {'OK' if len(sub)==exp[p] else 'MISMATCH'}) | "
              f"buckets+other={bsum+other}=={len(sub)} {'OK' if bsum+other==len(sub) else 'BAD'} | "
              f"Other={other} ({round(other/len(sub)*100,1)}%) | failed exact={'OK' if fails_ok else 'BAD'}")
    total_other = (ft.bucket == 'Other / mixed').mean() * 100
    print(f"  overall Other/mixed: {round(total_other,1)}%")

    with open(os.path.join(HERE, 'dashboard_data.json'), 'w') as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print('wrote dashboard_data.json')

    # inject into template → single self-contained HTML
    tpl_path = os.path.join(HERE, 'template.html')
    if os.path.exists(tpl_path):
        with open(tpl_path) as f:
            tpl = f.read()
        html = tpl.replace('__DATA_JSON__', json.dumps(data, ensure_ascii=False))
        for name in ('interview-intelligence.html', 'index.html'):  # index.html = hosting entry point
            with open(os.path.join(HERE, name), 'w') as f:
                f.write(html)
        print(f'wrote interview-intelligence.html + index.html  ({len(html)//1024} KB each, single self-contained file)')
    else:
        print('WARNING: template.html not found — skipped HTML build')
    return data

if __name__ == '__main__':
    main()
