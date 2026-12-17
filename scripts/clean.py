"""Clean Feedback_Responses from the sample workbook. Usage: python3 -I clean.py <input.xlsx> <outdir>"""
import sys, re, pandas as pd
from datetime import datetime

src, out = sys.argv[1], sys.argv[2]
x = pd.read_excel(src, sheet_name=None, dtype=object)
L, B, BM, F = x['Learners'], x['Batches'], x['Batch_Modules'], x['Feedback_Responses']
L['Email'] = L['Email'].str.strip().str.lower()

EMAIL_RE = r'[a-z0-9._+-]+@[a-z0-9-]+(\.[a-z0-9-]+)+'
canon = {re.sub(r'\s+', '', m).lower(): m for m in BM['Module'].unique()}
batch_of = dict(zip(L['Email'], L['Batch Code']))
name_of = dict(zip(L['Email'], L['Learner Name']))
course_of = dict(zip(B['Batch Code'], B['Course']))
trainer_of = {(r['Batch Code'], r['Module']): r['Trainer'] for _, r in BM.iterrows()}

def parse_ts(s):
    s = str(s).strip()
    for f in ('%d/%m/%Y %H:%M', '%Y-%m-%d %H:%M', '%b %d, %Y %I:%M %p'):
        try: return datetime.strptime(s, f)
        except ValueError: pass
    return pd.NaT

log, rejected, rows = [], [], []
def note(rule, n, detail): log.append({'Rule': rule, 'Rows affected': n, 'Action': detail})

fixed = dict(email=0, module=0, ts=0, rating=0)
for i, r in F.iterrows():
    rid = i + 2  # row number in the source sheet
    raw_email = r['Email']
    email = '' if pd.isna(raw_email) else str(raw_email)
    e = email.strip().lower()
    if e != email and email: fixed['email'] += 1
    reason = None
    if not e: reason = 'Missing email'
    elif not re.fullmatch(EMAIL_RE, e): reason = 'Invalid email format'
    elif e not in batch_of: reason = 'Email not registered'
    mod = canon.get(re.sub(r'\s+', '', str(r['Module'])).lower())
    if reason is None and mod is None: reason = 'Unknown module'
    if mod and mod != str(r['Module']): fixed['module'] += 1
    batch = batch_of.get(e)
    if reason is None and (batch, mod) not in trainer_of: reason = "Module not in learner's batch"
    ts = parse_ts(r['Timestamp'])
    if reason is None and pd.isna(ts): reason = 'Unparseable timestamp'
    if str(r['Timestamp']).strip()[:2].isdigit() is False or '/' not in str(r['Timestamp']): fixed['ts'] += 1
    if reason:
        d = {k: r[k] for k in F.columns}; d['Source Row'] = rid; d['Reject Reason'] = reason
        rejected.append(d); continue
    rec = dict(Timestamp=ts, Email=e, Learner=name_of[e], Batch=batch, Course=course_of[batch],
               Module=mod, Trainer=trainer_of[(batch, mod)])
    for col, k in (('Teaching (1-5)', 'Teaching'), ('Content (1-5)', 'Content'),
                   ('Pace (1-5)', 'Pace'), ('Overall (1-5)', 'Overall')):
        v = r[col]
        try: v = int(float(v))
        except (TypeError, ValueError): v = None
        if v is not None and not 1 <= v <= 5:
            fixed['rating'] += 1; v = None  # out-of-range -> blank, row kept
        rec[k] = v
    rec['Liked'] = '' if pd.isna(r['What did you like?']) else str(r['What did you like?']).strip()
    rec['Improve'] = '' if pd.isna(r['What can be improved?']) else str(r['What can be improved?']).strip()
    rec['Source Row'] = rid
    rows.append(rec)

C = pd.DataFrame(rows)
before = len(C)
# exact duplicates, then one response per learner per module (latest wins)
C = C.sort_values(['Timestamp', 'Source Row'])
exact = C.duplicated(['Email', 'Module', 'Timestamp', 'Teaching', 'Content', 'Pace', 'Overall', 'Liked', 'Improve'], keep='last')
for _, d in C[exact].iterrows():
    rejected.append({'Source Row': d['Source Row'], 'Email': d['Email'], 'Module': d['Module'], 'Timestamp': d['Timestamp'], 'Reject Reason': 'Exact duplicate submission'})
C = C[~exact]
dup = C.duplicated(['Email', 'Module'], keep='last')
for _, d in C[dup].iterrows():
    rejected.append({'Source Row': d['Source Row'], 'Email': d['Email'], 'Module': d['Module'], 'Timestamp': d['Timestamp'], 'Reject Reason': 'Superseded by a later resubmission'})
C = C[~dup].sort_values('Timestamp').reset_index(drop=True)
C['Timestamp'] = C['Timestamp'].dt.strftime('%Y-%m-%d %H:%M')

R = pd.DataFrame(rejected)
rc = R['Reject Reason'].value_counts().to_dict()
note('Rows in source', len(F), 'Feedback_Responses data rows')
note('Email: trim spaces / lowercase', fixed['email'], 'Normalised so the registered-email join works')
note('Module: spelling / case / spacing', fixed['module'], 'Mapped to the canonical name in Batch_Modules (e.g. "DeepLearning" -> "Deep Learning")')
note('Timestamp: mixed formats', fixed['ts'], 'dd/mm/yyyy, ISO and "Mon dd, yyyy hh:mm AM" all parsed to YYYY-MM-DD HH:MM (slash dates are day-first: values such as 24/10 only work that way)')
note('Ratings: out of range (0, 6)', fixed['rating'], 'Value blanked, row kept; the other ratings still count')
note('Ratings: blank after cleaning (missing or blanked)', int(C[['Teaching','Content','Pace','Overall']].isna().any(axis=1).sum()), 'Left blank; averages ignore blanks rather than treating them as 0')
for k, v in rc.items(): note('Rejected: ' + k, v, 'Moved to Rejected sheet with the reason, not deleted')
note('Clean rows', len(C), 'Feedback_Clean')
note('Trainer / Batch / Course', len(C), 'Looked up from Learners, Batches, Batch_Modules via email + module')
LG = pd.DataFrame(log)

cols = ['Timestamp','Email','Learner','Batch','Course','Module','Trainer','Teaching','Content','Pace','Overall','Liked','Improve']
with pd.ExcelWriter(f'{out}/Course_Feedback_Cleaned.xlsx') as w:
    C[cols].to_excel(w, 'Feedback_Clean', index=False)
    R.to_excel(w, 'Rejected', index=False)
    LG.to_excel(w, 'Cleaning_Log', index=False)
    L.to_excel(w, 'Learners', index=False); B.to_excel(w, 'Batches', index=False); BM.to_excel(w, 'Batch_Modules', index=False)
for n, d in (('Feedback_Clean', C[cols]), ('Learners', L), ('Batches', B), ('Batch_Modules', BM), ('Rejected', R), ('Cleaning_Log', LG)):
    d.to_csv(f'{out}/{n}.csv', index=False)
print(LG.to_string())
