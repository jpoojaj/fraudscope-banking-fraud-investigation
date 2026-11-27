"""FraudScope - Step 1: full-data analysis (6.36M rows) + fraud-risk model.
Run:  python 01_analysis_and_model.py <path_to_PaySim_csv> <output_dir>
Outputs aggregated tables + an investigator sample used by the Excel builder."""
import sys, pickle
import numpy as np, pandas as pd
from sklearn.ensemble import HistGradientBoostingClassifier
from sklearn.model_selection import train_test_split
from sklearn.metrics import roc_auc_score, average_precision_score

src = sys.argv[1] if len(sys.argv) > 1 else '/home/claude/data/PS_20174392719_1491204439457_log.csv'
out = sys.argv[2] if len(sys.argv) > 2 else '/home/claude/fraudscope/work'
import os; os.makedirs(out, exist_ok=True)

num = dict(step='int16', type='category', amount='float64', oldbalanceOrg='float64', newbalanceOrig='float64',
           oldbalanceDest='float64', newbalanceDest='float64', isFraud='int8', isFlaggedFraud='int8')
df = pd.read_csv(src, usecols=list(num), dtype=num)   # names are loaded later only for rows we need
df['type'] = df['type'].astype(str).astype('category')
df['hour'] = ((df.step.astype('int32') - 1) % 24).astype('int8')
df['day'] = (((df.step.astype('int32') - 1) // 24) + 1).astype('int8')
df['drain'] = ((df.oldbalanceOrg > 0) & (df.newbalanceOrig == 0) & ((df.oldbalanceOrg - df.amount).abs() < 0.01)).astype(int)
df['dest_zero'] = (df.oldbalanceDest == 0).astype(int)
df['orig_zero'] = (df.oldbalanceOrg == 0).astype(int)
df['err_orig'] = df.newbalanceOrig + df.amount - df.oldbalanceOrg
df['err_dest'] = df.oldbalanceDest + df.amount - df.newbalanceDest
df['night'] = df.hour.isin([0,1,2,3,4,5,6,7]).astype(int)
df['fa'] = df.amount*df.isFraud
df['is_tc'] = df.type.isin(['TRANSFER','CASH_OUT']).astype(int)

R = {}
R['n'] = len(df); R['fraud_n'] = int(df.isFraud.sum()); R['fraud_amt'] = float(df.loc[df.isFraud==1,'amount'].sum())
R['total_amt'] = float(df.amount.sum()); R['flagged_n'] = int(df.isFlaggedFraud.sum())
R['flagged_caught'] = int(((df.isFlaggedFraud==1)&(df.isFraud==1)).sum())

# by type
R['by_type'] = df.groupby('type', observed=True).agg(txns=('isFraud','size'), fraud=('isFraud','sum'),
        amount=('amount','sum'), fraud_amount=('fa','sum'), flagged=('isFlaggedFraud','sum')).reset_index()
# cube: type x day x hour
R['cube'] = df.groupby(['type','day','hour'], observed=True).agg(
        txns=('isFraud','size'), fraud=('isFraud','sum'), amount=('amount','sum'), fraud_amount=('fa','sum'),
        flagged=('isFlaggedFraud','sum')).reset_index()
# amount bands
bands = [0,1e3,1e4,5e4,1e5,2e5,5e5,1e6,2e6,5e6,1e7,np.inf]
labels = ['<1K','1K-10K','10K-50K','50K-100K','100K-200K','200K-500K','500K-1M','1M-2M','2M-5M','5M-10M','>10M']
tc0 = df[df.is_tc==1]
R['bands'] = tc0.groupby(pd.cut(tc0.amount, bands, labels=labels, right=False), observed=False).agg(
        txns=('isFraud','size'), fraud=('isFraud','sum'), fraud_amount=('fa','sum')).reset_index()
R['bands'].columns = ['band','txns','fraud','fraud_amount']
R['bands']['band'] = R['bands']['band'].astype(str)
# behaviour patterns
tc = tc0
pat = {}
for name, mask in {
    'Account fully drained (new bal = 0, amt = old bal)': tc.drain==1,
    'Destination had zero balance before': tc.dest_zero==1,
    'Origin balance was zero before': tc.orig_zero==1,
    'Night window (00:00-07:59)': tc.night==1,
    'Amount >= 200,000 (TRANSFER)': (tc.type=='TRANSFER')&(tc.amount>200000),
    'Amount >= 1,000,000': tc.amount>=1e6,
    'Existing bank flag (isFlaggedFraud)': tc.isFlaggedFraud==1,
    'Drained AND night': (tc.drain==1)&(tc.night==1),
    'Drained AND dest zero': (tc.drain==1)&(tc.dest_zero==1),
}.items():
    sub = tc[mask]; pat[name] = (len(sub), int(sub.isFraud.sum()), float(sub.loc[sub.isFraud==1,'amount'].sum()))
R['patterns'] = pat
# repeated mules
names = pd.read_csv(src, usecols=['nameOrig','nameDest'])
fr = df[df.isFraud==1]
fnames = names.loc[fr.index]
R['mule_dest_n'] = int(fnames.nameDest.nunique()); R['orig_n'] = int(fnames.nameOrig.nunique())
R['dest_dup'] = fnames.nameDest.value_counts().head(10).to_dict()
R['fraud_stats'] = fr.groupby('type', observed=True).amount.describe().reset_index()
R['legit_tc_stats'] = tc[tc.isFraud==0].groupby('type', observed=True).amount.describe().reset_index()
R['day_fraud'] = df.groupby('day').agg(txns=('isFraud','size'), fraud=('isFraud','sum')).reset_index()

# ---------- ML model (transparent comparison to rule score) ----------
feat = ['type_t','type_c','amount','oldbalanceOrg','newbalanceOrig','oldbalanceDest','newbalanceDest',
        'drain','dest_zero','orig_zero','err_orig','err_dest','hour','night']
m = tc.copy(); m['type_t'] = (m.type=='TRANSFER').astype('int8'); m['type_c'] = (m.type=='CASH_OUT').astype('int8')
del df; import gc; gc.collect()
Xtr, Xte, ytr, yte = train_test_split(m[feat], m.isFraud, test_size=0.3, stratify=m.isFraud, random_state=42)
clf = HistGradientBoostingClassifier(max_iter=150, learning_rate=0.1, random_state=42).fit(Xtr, ytr)
p = clf.predict_proba(Xte)[:,1]
R['auc'] = float(roc_auc_score(yte,p)); R['pr_auc'] = float(average_precision_score(yte,p))
th = []
for t in [0.9,0.7,0.5,0.3,0.1,0.05]:
    pred = p>=t; tp=int((pred&(yte==1)).sum()); fp=int((pred&(yte==0)).sum()); fn=int((~pred&(yte==1)).sum())
    th.append((t,tp,fp,fn,tp/max(tp+fp,1),tp/max(tp+fn,1)))
R['thresholds'] = th; R['test_n'] = len(yte); R['test_fraud'] = int(yte.sum())
m['ml_score'] = np.concatenate([clf.predict_proba(m[feat].iloc[i:i+500000])[:,1] for i in range(0,len(m),500000)])
from sklearn.inspection import permutation_importance
sub = Xte.sample(30000, random_state=1); pi = permutation_importance(clf, sub, yte.loc[sub.index], scoring='average_precision', n_repeats=3, random_state=1)
R['importance'] = sorted(zip(feat, pi.importances_mean), key=lambda x:-x[1])

# ---------- investigator sample: all fraud + weighted legit ----------
rng = np.random.RandomState(7)
rawall = pd.read_csv(src, usecols=['step','type','amount','oldbalanceOrg','newbalanceOrig','oldbalanceDest','newbalanceDest','isFraud','isFlaggedFraud'])
other = rawall[~rawall.type.isin(['TRANSFER','CASH_OUT'])].sample(4000, random_state=7).assign(ml_score=0.0); other_idx = other.index
del rawall; gc.collect()
m = m.join(names[['nameOrig','nameDest']]); other = other.join(names[['nameOrig','nameDest']])
cols = ['step','type','amount','nameOrig','oldbalanceOrg','newbalanceOrig','nameDest','oldbalanceDest','newbalanceDest','isFraud','isFlaggedFraud','ml_score']
legit_s = m[m.isFraud==0].sample(14000, random_state=7)
samp = pd.concat([m[m.isFraud==1][cols], legit_s[cols], other[cols]]).sample(frac=1, random_state=3).reset_index(drop=True)
samp.insert(0,'TxnID',['TX%06d'%i for i in range(1,len(samp)+1)])
R['sample'] = samp
R['sample_note'] = dict(fraud=int(samp.isFraud.sum()), legit=int((samp.isFraud==0).sum()))
# top alerts from FULL data by ML score (non-drain ones expose model value) + the highest drains by amount
top = m.sort_values(['ml_score','amount'], ascending=False).head(300)
R['top_full'] = top[cols].reset_index(drop=True)
pickle.dump(R, open(f'{out}/results.pkl','wb'))
print({k:R[k] for k in ['n','fraud_n','fraud_amt','flagged_n','flagged_caught','auc','pr_auc','mule_dest_n']})
print(R['thresholds']); print(R['importance'][:6]); print(len(samp))
