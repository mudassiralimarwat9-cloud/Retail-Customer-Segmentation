import os, json, sqlite3, textwrap, shutil
from pathlib import Path
import numpy as np, pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.preprocessing import StandardScaler
from sklearn.cluster import KMeans
from sklearn.metrics import adjusted_rand_score, silhouette_score
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT=Path(__file__).resolve().parent.parent
DATA=ROOT/'Data'; REPORTS=ROOT/'Reports'; FIG=REPORTS/'Figures'; DB=ROOT/'Database'; NB=ROOT/'Notebooks'
for p in [DATA,REPORTS,FIG,DB,NB]: p.mkdir(parents=True,exist_ok=True)
plt.rcParams.update({'figure.figsize':(8,5),'axes.titlesize':12,'axes.labelsize':10,'savefig.dpi':180,'font.size':9})

# Load raw source export and standardize fields
raw=pd.read_excel(DATA/'Online Retail.xlsx', engine='openpyxl')
raw.columns=[str(c).strip() for c in raw.columns]
raw['InvoiceNo']=raw['InvoiceNo'].astype(str)
raw['InvoiceDate']=pd.to_datetime(raw['InvoiceDate'], errors='coerce')
raw['CustomerID']=pd.to_numeric(raw['CustomerID'], errors='coerce')
raw['Quantity']=pd.to_numeric(raw['Quantity'], errors='coerce')
raw['UnitPrice']=pd.to_numeric(raw['UnitPrice'], errors='coerce')
raw=raw.dropna(subset=['InvoiceNo','InvoiceDate','Quantity','UnitPrice'])

# Sequential and documented cleaning: deduplicate, then apply customer-level validity rules
steps=[]
def record(label, frame): steps.append({'Step':label,'Rows_Remaining':len(frame),'Rows_Removed':0})
record('Raw source rows',raw)
x=raw.drop_duplicates().copy(); record('After exact-duplicate removal',x)
x=x[x.CustomerID.notna()].copy(); record('After missing CustomerID removal',x)
x=x[~x.InvoiceNo.str.startswith('C')].copy(); record('After cancellation removal',x)
x=x[x.Quantity>0].copy(); record('After non-positive quantity removal',x)
x=x[x.UnitPrice>0].copy(); record('After non-positive price removal',x)
for i in range(1,len(steps)): steps[i]['Rows_Removed']=steps[i-1]['Rows_Remaining']-steps[i]['Rows_Remaining']
clean=x.copy(); clean['TotalPrice']=clean.Quantity*clean.UnitPrice
clean.to_csv(DATA/'online_retail_clean_final.csv',index=False)
pd.DataFrame(steps).to_csv(REPORTS/'cleaning_waterfall.csv',index=False)
cleaning_summary = pd.DataFrame([
 {'Metric':'Original Rows','Value':len(raw)},
 {'Metric':'Clean Rows','Value':len(clean)},
 {'Metric':'Removed Rows','Value':len(raw)-len(clean)},
 {'Metric':'Unique Customers','Value':clean.CustomerID.nunique()},
 {'Metric':'Distinct Invoices','Value':clean.InvoiceNo.nunique()},
 {'Metric':'Total Sales','Value':round((clean.Quantity*clean.UnitPrice).sum(),2)},
 {'Metric':'Missing Customer IDs Remaining','Value':clean.CustomerID.isna().sum()},
 {'Metric':'Non-positive Quantities Remaining','Value':(clean.Quantity<=0).sum()},
 {'Metric':'Non-positive Prices Remaining','Value':(clean.UnitPrice<=0).sum()}])
cleaning_summary.to_csv(REPORTS/'cleaning_summary.csv',index=False)

# Main RFM dataset
snapshot=clean.InvoiceDate.max().normalize()+pd.Timedelta(days=1)
rfm=clean.groupby('CustomerID').agg(
 Recency=('InvoiceDate',lambda s:(snapshot-s.max().normalize()).days),
 Frequency=('InvoiceNo','nunique'),
 Monetary=('TotalPrice','sum'),
 Total_Quantity=('Quantity','sum'),
 Last_Purchase=('InvoiceDate','max')
)
rfm.to_csv(DATA/'customer_rfm.csv')
rfm['Value_Segment']=pd.qcut(rfm.Monetary.rank(method='first'),q=3,labels=['Low Value','Medium Value','High Value'])
seg=rfm.groupby('Value_Segment',observed=False).agg(Total_Customers=('Monetary','size'),Average_Monetary=('Monetary','mean'),Total_Monetary=('Monetary','sum')).reset_index()
seg.to_csv(REPORTS/'monetary_segment_profile.csv',index=False)

# KMeans and k evaluation
features=np.log1p(rfm[['Recency','Frequency','Monetary']])
scaler=StandardScaler(); Z=scaler.fit_transform(features)
k_rows=[]
for k in range(2,7):
 model=KMeans(n_clusters=k,random_state=42,n_init=20)
 labs=model.fit_predict(Z)
 sil=silhouette_score(Z,labs,sample_size=min(2500,len(Z)),random_state=42)
 k_rows.append({'k':k,'Inertia':model.inertia_,'Silhouette_Sample_2500':sil})
k_eval=pd.DataFrame(k_rows); k_eval.to_csv(REPORTS/'k_selection_metrics.csv',index=False)
model=KMeans(n_clusters=3,random_state=42,n_init=20)
rfm['KMeans_Cluster']=model.fit_predict(Z)
cluster=rfm.groupby('KMeans_Cluster').agg(Total_Customers=('Monetary','size'),Average_Recency=('Recency','mean'),Average_Frequency=('Frequency','mean'),Average_Monetary=('Monetary','mean'),Total_Monetary=('Monetary','sum')).round(2).reset_index()
cluster.to_csv(REPORTS/'cluster_analysis.csv',index=False)
ct=pd.crosstab(rfm.Value_Segment,rfm.KMeans_Cluster)
ct.to_csv(REPORTS/'segmentation_comparison.csv')
quantile_kmeans_ari=adjusted_rand_score(rfm.Value_Segment,rfm.KMeans_Cluster)

# Time windows: use fixed snapshot and compare only customers active in BOTH windows
start_dates={'3 months':snapshot-pd.DateOffset(months=3),'6 months':snapshot-pd.DateOffset(months=6),'12 months':snapshot-pd.DateOffset(months=12)}
win_rfm={}; win_labels={}
for name,start in start_dates.items():
 wd=clean[(clean.InvoiceDate>=start)&(clean.InvoiceDate<snapshot)]
 wr=wd.groupby('CustomerID').agg(Recency=('InvoiceDate',lambda s:(snapshot-s.max().normalize()).days),Frequency=('InvoiceNo','nunique'),Monetary=('TotalPrice','sum'))
 win_rfm[name]=wr
 f=np.log1p(wr[['Recency','Frequency','Monetary']]); z=StandardScaler().fit_transform(f)
 win_labels[name]=pd.Series(KMeans(n_clusters=3,random_state=42,n_init=20).fit_predict(z),index=wr.index)
window_rows=[]
for a,b in [('3 months','6 months'),('6 months','12 months'),('3 months','12 months')]:
 common=win_labels[a].index.intersection(win_labels[b].index)
 score=adjusted_rand_score(win_labels[a].loc[common],win_labels[b].loc[common])
 window_rows.append({'Comparison':f'{a} vs {b}','ARI_Score':score,'Common_Customers':len(common),'Customers_A':len(win_labels[a]),'Customers_B':len(win_labels[b])})
window_df=pd.DataFrame(window_rows); window_df.to_csv(REPORTS/'time_window_ari_results.csv',index=False)
(REPORTS/'ari_observation.txt').write_text('Observation-window segmentation stability (ARI):\n'+window_df.to_string(index=False)+'\nARI equals 1 for identical partitions and is near 0 for chance-level agreement. Scores are computed only on customers active in both windows.',encoding='utf-8')

# Cleaning policy A vs B: both start from deduplicated source. A excludes returns/cancellations; B nets returns.
policy=raw.drop_duplicates().copy()
policy['TotalPrice']=policy.Quantity*policy.UnitPrice
policy=policy[(policy.CustomerID.notna())&(policy.Quantity!=0)&(policy.UnitPrice>0)].copy()
policy_b=policy.groupby('CustomerID').TotalPrice.sum().rename('Monetary_B')
policy_a=clean.groupby('CustomerID').TotalPrice.sum().rename('Monetary_A')
pol=pd.concat([policy_a,policy_b],axis=1,join='inner').dropna()
pol['Segment_A']=pd.qcut(pol.Monetary_A.rank(method='first'),3,labels=['Low Value','Medium Value','High Value'])
pol['Segment_B']=pd.qcut(pol.Monetary_B.rank(method='first'),3,labels=['Low Value','Medium Value','High Value'])
policy_ari=adjusted_rand_score(pol.Segment_A,pol.Segment_B)
policy_ct=pd.crosstab(pol.Segment_A,pol.Segment_B)
pol.reset_index().to_csv(REPORTS/'policy_A_B_monetary_comparison.csv',index=False)
policy_ct.to_csv(REPORTS/'policy_A_B_segment_comparison.csv')
pd.DataFrame([{'Comparison':'Policy A vs Policy B','ARI_Score':policy_ari,'Common_Customers':len(pol),'Mean_Monetary_A':pol.Monetary_A.mean(),'Mean_Monetary_B':pol.Monetary_B.mean(),'Customers_Changing_Segment':int((pol.Segment_A!=pol.Segment_B).sum())}]).to_csv(REPORTS/'policy_A_B_ari_results.csv',index=False)

# Bootstrap stability: resample transaction rows with replacement; compare customer quantile segments to baseline
base_seg=pd.qcut(rfm.Monetary.rank(method='first'),3,labels=['Low Value','Medium Value','High Value'])
boot=[]
for i in range(20):
 sample=clean.sample(n=len(clean),replace=True,random_state=42+i)
 sm=sample.groupby('CustomerID').TotalPrice.sum().rename('Monetary')
 common=base_seg.index.intersection(sm.index)
 sseg=pd.qcut(sm.loc[common].rank(method='first'),3,labels=['Low Value','Medium Value','High Value'])
 score=adjusted_rand_score(base_seg.loc[common],sseg)
 boot.append({'Iteration':i+1,'ARI_Score':score,'Common_Customers':len(common)})
bootdf=pd.DataFrame(boot); bootdf.to_csv(REPORTS/'bootstrap_stability_results.csv',index=False)

# Country SQL aggregation and customer SQL RFM
conn=sqlite3.connect(DB/'retail_project.db')
clean.to_sql('retail_transactions',conn,if_exists='replace',index=False)
country_sql=pd.read_sql_query('''SELECT Country, COUNT(DISTINCT InvoiceNo) AS Total_Invoices, SUM(Quantity) AS Total_Quantity, ROUND(SUM(Quantity*UnitPrice),2) AS Total_Sales FROM retail_transactions GROUP BY Country ORDER BY Total_Sales DESC''',conn)
country_sql.to_csv(REPORTS/'sql_country_aggregation.csv',index=False)
sql_rfm=pd.read_sql_query('''WITH d AS (SELECT date(MAX(InvoiceDate), '+1 day') AS ref FROM retail_transactions) SELECT CustomerID, CAST(julianday((SELECT ref FROM d))-julianday(date(MAX(InvoiceDate))) AS INTEGER) AS Recency, COUNT(DISTINCT InvoiceNo) AS Frequency, ROUND(SUM(Quantity*UnitPrice),2) AS Monetary FROM retail_transactions GROUP BY CustomerID ORDER BY CustomerID''',conn)
sql_rfm.to_csv(REPORTS/'sql_customer_rfm.csv',index=False)
sql_agg=pd.read_sql_query('''SELECT CustomerID, COUNT(DISTINCT InvoiceNo) AS Purchase_Frequency, SUM(Quantity) AS Total_Quantity, ROUND(SUM(Quantity*UnitPrice),2) AS Total_Spending FROM retail_transactions GROUP BY CustomerID ORDER BY Total_Spending DESC''',conn)
sql_agg.to_csv(REPORTS/'sql_customer_aggregation.csv',index=False)
# Python/SQL recency is aligned by date-level convention; compare values
py=rfm.reset_index()[['CustomerID','Recency','Frequency','Monetary']]
val=py.merge(sql_rfm,on='CustomerID',suffixes=('_Python','_SQL'))
validation=pd.DataFrame([
 {'Metric':'Customer count','Maximum_Difference':abs(len(py)-len(sql_rfm)),'Status':'Exact match' if len(py)==len(sql_rfm) else 'Review'},
 {'Metric':'Recency (calendar days)','Maximum_Difference':(val.Recency_Python-val.Recency_SQL).abs().max(),'Status':'Exact match' if (val.Recency_Python-val.Recency_SQL).abs().max()==0 else 'Review'},
 {'Metric':'Frequency','Maximum_Difference':(val.Frequency_Python-val.Frequency_SQL).abs().max(),'Status':'Exact match' if (val.Frequency_Python-val.Frequency_SQL).abs().max()==0 else 'Review'},
 {'Metric':'Monetary','Maximum_Difference':(val.Monetary_Python-val.Monetary_SQL).abs().max(),'Status':'Rounding difference' if (val.Monetary_Python-val.Monetary_SQL).abs().max()<0.01 else 'Review'},
 {'Metric':'Total sales (£)','Maximum_Difference':abs(clean.TotalPrice.sum()-sql_agg.Total_Spending.sum()),'Status':'Exact match' if round(clean.TotalPrice.sum(),2)==round(sql_agg.Total_Spending.sum(),2) else 'Review'}])
validation.to_csv(REPORTS/'sql_python_validation.csv',index=False)
conn.close()

# Core result summary
final_results=pd.DataFrame([
 {'Experiment':'Quantile vs K-Means ARI','ARI_Score':quantile_kmeans_ari},
 *[{'Experiment':r.Comparison,'ARI_Score':r.ARI_Score} for r in window_df.itertuples()],
 {'Experiment':'Cleaning Policy A vs B','ARI_Score':policy_ari},
 {'Experiment':'Bootstrap Average','ARI_Score':bootdf.ARI_Score.mean()}])
final_results.to_csv(REPORTS/'final_research_results.csv',index=False)

# Figure helpers

def savefig(name):
 plt.tight_layout(); plt.savefig(FIG/name,bbox_inches='tight'); plt.close()
# Workflow diagram
fig,ax=plt.subplots(figsize=(11,2.4)); ax.axis('off')
boxes=['Online Retail.xlsx','Python cleaning\n& validation','Clean CSV','SQLite database','SQL aggregation\n& validation','RFM + K-Means\nsegmentation','Stability tests\n& reporting']
xs=np.linspace(.07,.93,len(boxes))
for i,(xx,lab) in enumerate(zip(xs,boxes)):
 ax.text(xx,.55,lab,ha='center',va='center',bbox=dict(boxstyle='round,pad=0.6',fc='#eaf2f8',ec='#34495e'),transform=ax.transAxes,fontsize=8)
 if i<len(boxes)-1: ax.annotate('',xy=(xs[i+1]-.055,.55),xytext=(xx+.055,.55),xycoords=ax.transAxes,arrowprops=dict(arrowstyle='->',lw=1.3))
plt.title('End-to-end project workflow'); savefig('figure_01_workflow.png')
# Cleaning waterfall as horizontal bars
cwf=pd.DataFrame(steps)
plt.figure(figsize=(9,4.8)); plt.barh(cwf.Step[::-1],cwf.Rows_Remaining[::-1]);
for i,v in enumerate(cwf.Rows_Remaining[::-1]): plt.text(v+3500,i,f'{v:,}',va='center',fontsize=8)
plt.xlabel('Rows remaining'); plt.title('Data-cleaning waterfall (sequential rules)'); savefig('figure_02_cleaning_waterfall.png')
# RFM distributions
fig,axs=plt.subplots(1,3,figsize=(12,3.6))
for ax,col in zip(axs,['Recency','Frequency','Monetary']): ax.hist(np.log1p(rfm[col]),bins=35); ax.set_title(f'log1p({col})'); ax.set_xlabel('Transformed value'); ax.set_ylabel('Customers')
fig.suptitle('RFM feature distributions after log1p transformation'); fig.tight_layout(); fig.savefig(FIG/'figure_03_rfm_distributions.png',bbox_inches='tight'); plt.close(fig)
# Segment profile total sales and average
fig,axs=plt.subplots(1,2,figsize=(10,4)); axs[0].bar(seg.Value_Segment.astype(str),seg.Total_Monetary); axs[0].set_title('Total monetary by segment'); axs[0].tick_params(axis='x',rotation=20); axs[1].bar(seg.Value_Segment.astype(str),seg.Average_Monetary); axs[1].set_title('Average monetary by segment'); axs[1].tick_params(axis='x',rotation=20); fig.tight_layout(); fig.savefig(FIG/'figure_04_segment_profile.png',bbox_inches='tight'); plt.close(fig)
# elbow/silhouette
fig,ax1=plt.subplots(figsize=(8,4)); ax1.plot(k_eval.k,k_eval.Inertia,marker='o'); ax1.set_xlabel('Number of clusters (k)'); ax1.set_ylabel('Inertia'); ax1.set_title('K-Means model selection'); ax2=ax1.twinx(); ax2.plot(k_eval.k,k_eval.Silhouette_Sample_2500,marker='s',linestyle='--'); ax2.set_ylabel('Silhouette score (sample of up to 2,500)'); fig.tight_layout(); fig.savefig(FIG/'figure_05_k_selection.png',bbox_inches='tight'); plt.close(fig)
# cluster profile standardized means
prof=rfm.groupby('KMeans_Cluster')[['Recency','Frequency','Monetary']].mean(); prof_z=(prof-prof.mean())/prof.std(ddof=0)
prof_z.plot(kind='bar',figsize=(8,4)); plt.title('Standardized mean RFM by K-Means cluster'); plt.ylabel('Z-score'); plt.xticks(rotation=0); savefig('figure_06_cluster_profile.png')
# scatter
plt.figure(figsize=(7,5));
for cl,g in rfm.groupby('KMeans_Cluster'): plt.scatter(g.Frequency,g.Monetary,s=10,alpha=.45,label=f'Cluster {cl}')
plt.xscale('log'); plt.yscale('log'); plt.xlabel('Purchase frequency (log scale)'); plt.ylabel('Monetary (£, log scale)'); plt.title('Customer clusters: frequency vs monetary'); plt.legend(); savefig('figure_07_cluster_scatter.png')
# cross-tab heatmap
plt.figure(figsize=(6,4)); sns.heatmap(ct,annot=True,fmt='d',cmap='Blues'); plt.title(f'Quantile segments vs K-Means (ARI={quantile_kmeans_ari:.3f})'); plt.xlabel('K-Means cluster'); plt.ylabel('Monetary quantile segment'); savefig('figure_08_quantile_kmeans_heatmap.png')
# validation summary
plt.figure(figsize=(8,3.8)); vd=validation[validation.Metric.isin(['Recency (calendar days)','Frequency','Monetary'])]; plt.bar(vd.Metric,vd.Maximum_Difference); plt.title('Maximum absolute difference: SQL vs Python'); plt.ylabel('Maximum absolute difference'); plt.xticks(rotation=15); savefig('figure_09_sql_validation.png')
# time windows
plt.figure(figsize=(7,4)); plt.bar(window_df.Comparison,window_df.ARI_Score); plt.ylim(0,1); plt.ylabel('Adjusted Rand Index'); plt.title('Segmentation stability across observation windows');
for i,v in enumerate(window_df.ARI_Score): plt.text(i,v+.02,f'{v:.3f}',ha='center')
savefig('figure_10_time_window_ari.png')
# Policy
plt.figure(figsize=(6,4)); sns.heatmap(policy_ct,annot=True,fmt='d',cmap='Purples'); plt.title(f'Policy A vs B segment transitions (ARI={policy_ari:.3f})'); plt.xlabel('Policy B: net returns'); plt.ylabel('Policy A: purchases only'); savefig('figure_11_policy_comparison.png')
# bootstrap
plt.figure(figsize=(7,4)); plt.hist(bootdf.ARI_Score,bins=8); plt.axvline(bootdf.ARI_Score.mean(),linestyle='--',label=f'Mean = {bootdf.ARI_Score.mean():.3f}'); plt.xlabel('Adjusted Rand Index'); plt.title('Bootstrap stability across 20 resamples'); plt.legend(); savefig('figure_12_bootstrap_ari.png')
# Country charts
country_top=country_sql.head(10).sort_values('Total_Sales'); plt.figure(figsize=(8,5)); plt.barh(country_top.Country,country_top.Total_Sales); plt.xlabel('Sales (£)'); plt.title('Top 10 countries by sales'); savefig('figure_13_country_sales.png')
country_no_uk=country_sql[country_sql.Country!='United Kingdom'].head(10).sort_values('Total_Sales'); plt.figure(figsize=(8,5)); plt.barh(country_no_uk.Country,country_no_uk.Total_Sales); plt.xlabel('Sales (£)'); plt.title('Top countries excluding the United Kingdom'); savefig('figure_14_country_sales_ex_uk.png')
# Summary ARI chart
summary_ari=pd.DataFrame([('3 vs 6 months',window_df.iloc[0].ARI_Score),('6 vs 12 months',window_df.iloc[1].ARI_Score),('3 vs 12 months',window_df.iloc[2].ARI_Score),('Policy A vs B',policy_ari),('Bootstrap mean',bootdf.ARI_Score.mean()),('Quantile vs K-Means',quantile_kmeans_ari)],columns=['Experiment','ARI'])
plt.figure(figsize=(9,4)); plt.bar(summary_ari.Experiment,summary_ari.ARI); plt.ylim(0,1); plt.ylabel('ARI'); plt.title('Summary of segmentation agreement and stability'); plt.xticks(rotation=20,ha='right'); savefig('figure_15_summary_ari.png')

# Write reproducible notebook with clear methodology and code cells
cells=[]
def md(s): cells.append({'cell_type':'markdown','metadata':{},'source':s.splitlines(True)})
def code(s): cells.append({'cell_type':'code','execution_count':None,'metadata':{},'outputs':[],'source':s.splitlines(True)})
md('# Retail Customer Segmentation and SQL Aggregation\n\nThis notebook is the reproducible final pipeline. Run from the `Notebooks` folder. It uses a consistent deduplication and cleaning sequence, rebuilds the SQLite database, and regenerates the report tables and figures.')
code("from pathlib import Path\nimport sqlite3\nimport numpy as np, pandas as pd\nimport matplotlib.pyplot as plt\nfrom sklearn.preprocessing import StandardScaler\nfrom sklearn.cluster import KMeans\nfrom sklearn.metrics import adjusted_rand_score, silhouette_score\n\nROOT = Path('..')\nDATA, REPORTS, FIG = ROOT/'Data', ROOT/'Reports', ROOT/'Reports'/'Figures'\nREPORTS.mkdir(exist_ok=True); FIG.mkdir(exist_ok=True)\ndf = pd.read_excel(DATA/'Online Retail.xlsx')\ndf['InvoiceNo'] = df['InvoiceNo'].astype(str)\ndf['InvoiceDate'] = pd.to_datetime(df['InvoiceDate'])\nprint('Raw shape:', df.shape)")
md('## 1. Sequential data cleaning\n\nExact duplicates are removed first. Then rows without CustomerID, cancellations, non-positive quantities and non-positive prices are excluded. Counts are recorded after each rule so the waterfall is reproducible.')
code("steps=[]\ndef track(label, data): steps.append({'Step':label,'Rows_Remaining':len(data)})\ntrack('Raw source rows',df)\nclean=df.drop_duplicates().copy(); track('After exact-duplicate removal',clean)\nclean=clean[clean.CustomerID.notna()].copy(); track('After missing CustomerID removal',clean)\nclean=clean[~clean.InvoiceNo.str.startswith('C')].copy(); track('After cancellation removal',clean)\nclean=clean[clean.Quantity>0].copy(); track('After non-positive quantity removal',clean)\nclean=clean[clean.UnitPrice>0].copy(); track('After non-positive price removal',clean)\nfor i in range(1,len(steps)): steps[i]['Rows_Removed']=steps[i-1]['Rows_Remaining']-steps[i]['Rows_Remaining']\nclean['TotalPrice']=clean.Quantity*clean.UnitPrice\npd.DataFrame(steps).to_csv(REPORTS/'cleaning_waterfall.csv',index=False)\nclean.to_csv(DATA/'online_retail_clean_final.csv',index=False)\nprint(pd.DataFrame(steps)); print('Clean rows:',len(clean),'Customers:',clean.CustomerID.nunique(),'Sales:',clean.TotalPrice.sum())")
md('## 2. RFM features and monetary quantiles')
code("snapshot=clean.InvoiceDate.max().normalize()+pd.Timedelta(days=1)\nrfm=clean.groupby('CustomerID').agg(Recency=('InvoiceDate',lambda s:(snapshot-s.max().normalize()).days),Frequency=('InvoiceNo','nunique'),Monetary=('TotalPrice','sum'),Total_Quantity=('Quantity','sum'))\nrfm.to_csv(DATA/'customer_rfm.csv')\nrfm['Value_Segment']=pd.qcut(rfm.Monetary.rank(method='first'),3,labels=['Low Value','Medium Value','High Value'])\nsegment=rfm.groupby('Value_Segment',observed=False).agg(Total_Customers=('Monetary','size'),Average_Monetary=('Monetary','mean'),Total_Monetary=('Monetary','sum'))\nsegment.to_csv(REPORTS/'monetary_segment_profile.csv'); display(segment)")
md('## 3. K-Means and choice of k\n\nRFM features are transformed with log1p and standardized. Inertia and a reproducible silhouette estimate (fixed random state, sample up to 2,500) are computed for k=2…6. The final model uses k=3 to align with the three monetary quantile groups and to keep the comparison interpretable; the metrics are reported as diagnostics rather than proof that k=3 is uniquely optimal.')
code("from sklearn.metrics import silhouette_score\nZ=StandardScaler().fit_transform(np.log1p(rfm[['Recency','Frequency','Monetary']]))\nmetrics=[]\nfor k in range(2,7):\n m=KMeans(n_clusters=k,random_state=42,n_init=20); labels=m.fit_predict(Z)\n metrics.append({'k':k,'Inertia':m.inertia_,'Silhouette_Sample_2500':silhouette_score(Z,labels,sample_size=min(2500,len(Z)),random_state=42)})\nk_metrics=pd.DataFrame(metrics); k_metrics.to_csv(REPORTS/'k_selection_metrics.csv',index=False); display(k_metrics)\nkm=KMeans(n_clusters=3,random_state=42,n_init=20); rfm['KMeans_Cluster']=km.fit_predict(Z)\ncluster=rfm.groupby('KMeans_Cluster').agg(Total_Customers=('Monetary','size'),Average_Recency=('Recency','mean'),Average_Frequency=('Frequency','mean'),Average_Monetary=('Monetary','mean'))\ncluster.to_csv(REPORTS/'cluster_analysis.csv'); display(cluster)\nct=pd.crosstab(rfm.Value_Segment,rfm.KMeans_Cluster); ct.to_csv(REPORTS/'segmentation_comparison.csv')\nprint('Quantile vs K-Means ARI:',adjusted_rand_score(rfm.Value_Segment,rfm.KMeans_Cluster))")
md('## 4. Observation-window stability\n\nAll windows use the same snapshot date. The start date is the snapshot minus 3, 6 or 12 calendar months. Each window is segmented using customers with at least one valid purchase inside that window. ARI is calculated only on customers present in both windows being compared; inactive customers are not artificially assigned zero-spend segments.')
code("starts={f'{m} months':snapshot-pd.DateOffset(months=m) for m in [3,6,12]}\nlabels={}\nfor name,start in starts.items():\n w=clean[(clean.InvoiceDate>=start)&(clean.InvoiceDate<snapshot)]\n r=w.groupby('CustomerID').agg(Recency=('InvoiceDate',lambda s:(snapshot-s.max().normalize()).days),Frequency=('InvoiceNo','nunique'),Monetary=('TotalPrice','sum'))\n z=StandardScaler().fit_transform(np.log1p(r[['Recency','Frequency','Monetary']]))\n labels[name]=pd.Series(KMeans(n_clusters=3,random_state=42,n_init=20).fit_predict(z),index=r.index)\nresults=[]\nfor a,b in [('3 months','6 months'),('6 months','12 months'),('3 months','12 months')]:\n common=labels[a].index.intersection(labels[b].index)\n results.append({'Comparison':f'{a} vs {b}','ARI_Score':adjusted_rand_score(labels[a].loc[common],labels[b].loc[common]),'Common_Customers':len(common)})\nwindow_results=pd.DataFrame(results); window_results.to_csv(REPORTS/'time_window_ari_results.csv',index=False); display(window_results)")
md('## 5. Cleaning-policy sensitivity\n\nPolicy A excludes returns/cancellations and includes only positive purchase quantities. Policy B retains non-zero return/cancellation quantities and nets their monetary values. Both policies remove exact duplicate source rows and require a CustomerID and positive UnitPrice.')
code("policy=df.drop_duplicates().copy(); policy['TotalPrice']=policy.Quantity*policy.UnitPrice\npolicy=policy[(policy.CustomerID.notna())&(policy.Quantity!=0)&(policy.UnitPrice>0)]\nA=clean.groupby('CustomerID').TotalPrice.sum().rename('A'); B=policy.groupby('CustomerID').TotalPrice.sum().rename('B'); comp=pd.concat([A,B],axis=1).fillna(0)\ncomp['Segment_A']=pd.qcut(comp.A.rank(method='first'),3,labels=['Low Value','Medium Value','High Value'])\ncomp['Segment_B']=pd.qcut(comp.B.rank(method='first'),3,labels=['Low Value','Medium Value','High Value'])\nprint('Policy A vs B ARI:',adjusted_rand_score(comp.Segment_A,comp.Segment_B)); display(pd.crosstab(comp.Segment_A,comp.Segment_B))")
md('## 6. Bootstrap stability\n\nTwenty row-level bootstrap samples are drawn with replacement using fixed seeds 42–61. For each sample, customer monetary totals are recomputed and quantile segments are compared with the baseline for customers represented in both.')
code("base=pd.qcut(rfm.Monetary.rank(method='first'),3,labels=['Low Value','Medium Value','High Value']); scores=[]\nfor i in range(20):\n s=clean.sample(n=len(clean),replace=True,random_state=42+i).groupby('CustomerID').TotalPrice.sum()\n common=base.index.intersection(s.index); seg=pd.qcut(s.loc[common].rank(method='first'),3,labels=['Low Value','Medium Value','High Value'])\n scores.append({'Iteration':i+1,'ARI_Score':adjusted_rand_score(base.loc[common],seg),'Common_Customers':len(common)})\nboot=pd.DataFrame(scores); boot.to_csv(REPORTS/'bootstrap_stability_results.csv',index=False); display(boot.describe())")
md('## 7. SQLite SQL aggregation and validation')
code("con=sqlite3.connect(ROOT/'Database'/'retail_project.db'); clean.to_sql('retail_transactions',con,if_exists='replace',index=False)\ncountry=pd.read_sql_query('''SELECT Country, COUNT(DISTINCT InvoiceNo) AS Total_Invoices, SUM(Quantity) AS Total_Quantity, ROUND(SUM(Quantity*UnitPrice),2) AS Total_Sales FROM retail_transactions GROUP BY Country ORDER BY Total_Sales DESC''',con)\ncustomer_rfm=pd.read_sql_query('''WITH d AS (SELECT date(MAX(InvoiceDate), '+1 day') AS ref FROM retail_transactions) SELECT CustomerID, CAST(julianday((SELECT ref FROM d))-julianday(date(MAX(InvoiceDate))) AS INTEGER) AS Recency, COUNT(DISTINCT InvoiceNo) AS Frequency, ROUND(SUM(Quantity*UnitPrice),2) AS Monetary FROM retail_transactions GROUP BY CustomerID''',con)\ndisplay(country.head(10)); display(customer_rfm.head()); con.close()")
md('## 8. Interpretation\n\nARI=1 indicates identical partitions; a value near 0 indicates chance-level agreement. Negative values are possible and indicate less agreement than expected by chance. The time-window comparisons therefore indicate meaningful segmentation drift, while the bootstrap scores quantify repeatability under transaction resampling. Business use should fix and document the observation window and return policy before operationalizing segments.')
nb={'cells':cells,'metadata':{'kernelspec':{'display_name':'Python 3','language':'python','name':'python3'},'language_info':{'name':'python','version':'3.x'}},'nbformat':4,'nbformat_minor':5}
with open(NB/'02_final_reproducible_analysis.ipynb','w',encoding='utf-8') as f: json.dump(nb,f,ensure_ascii=False,indent=1)

# Report document helpers

def add_caption(doc, text):
 p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run(text); r.italic=True; r.font.size=Pt(9)
def add_figure(doc, filename, caption, width=6.2):
 p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run().add_picture(str(FIG/filename),width=Inches(width)); add_caption(doc,caption)
def add_table(doc, df, money_cols=None):
 t=doc.add_table(rows=1, cols=len(df.columns)); t.style='Light Shading Accent 1'
 for j,c in enumerate(df.columns): t.rows[0].cells[j].text=str(c)
 for _,row in df.iterrows():
  cells=t.add_row().cells
  for j,v in enumerate(row):
   if isinstance(v,(float,np.floating)): s=f'{v:,.3f}'
   elif isinstance(v,(int,np.integer)): s=f'{v:,}'
   else: s=str(v)
   cells[j].text=s
 return t

doc=Document(); sec=doc.sections[0]; sec.top_margin=Inches(.7); sec.bottom_margin=Inches(.7); sec.left_margin=Inches(.8); sec.right_margin=Inches(.8)
styles=doc.styles; styles['Normal'].font.name='Times New Roman'; styles['Normal'].font.size=Pt(10.5)
for st in ['Heading 1','Heading 2','Heading 3']: styles[st].font.name='Times New Roman'
# title page
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run('\n\n\nRETAIL CUSTOMER SEGMENTATION AND SQL AGGREGATION').bold=True; p.runs[0].font.size=Pt(19)
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; r=p.add_run('\nA data analytics project using the UCI Online Retail dataset'); r.italic=True; r.font.size=Pt(13)
for line in ['\n\nStudent Name: [Enter student name]','Student ID: [Enter student ID]','Programme / Semester: [Enter programme and semester]','Course / Instructor: [Enter course and instructor]','Submission Date: [Enter date]']:
 p=doc.add_paragraph(line); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
p=doc.add_paragraph('\n'); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
p=doc.add_paragraph(''); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.add_run('Prepared using Python, pandas, scikit-learn and SQLite').italic=True
doc.add_page_break()

doc.add_heading('Abstract',0)
doc.add_paragraph(f"This project analyses the UCI Online Retail transaction dataset, which contains {len(raw):,} source rows from {raw.InvoiceDate.min().date()} to {raw.InvoiceDate.max().date()}. After exact-duplicate removal and sequential filtering of missing customer identifiers, cancellation invoices, non-positive quantities and non-positive prices, {len(clean):,} records representing {rfm.shape[0]:,} customers remain. Customer recency, frequency and monetary value (RFM) are calculated and used for monetary quantile segmentation and K-Means clustering. The project also evaluates agreement between segmentation methods, sensitivity to 3-, 6- and 12-month observation windows, sensitivity to return-handling policy, and bootstrap stability. SQL aggregations are executed in SQLite and checked against Python results. The analysis finds that customer partitions vary materially across observation windows, whereas policy and bootstrap comparisons show stronger agreement. These results indicate that segmentation should be operationalized only after the observation window and return policy are explicitly standardized.")
doc.add_heading('1. Introduction',1)
doc.add_paragraph('Retail businesses serve customers with different purchasing patterns and monetary contributions. Customer segmentation helps organize these differences into interpretable groups that can support retention, loyalty and reactivation decisions. This project applies RFM analysis and K-Means clustering to transaction-level retail data, while using SQL aggregation to independently summarize sales and customer activity.')
doc.add_paragraph('The objectives are to: (1) clean and prepare transaction data; (2) calculate customer-level RFM measures; (3) create three monetary quantile segments; (4) compare these segments with K-Means clusters; (5) test segmentation stability across observation windows, return policies and bootstrap samples; and (6) validate SQL aggregations against Python calculations.')
doc.add_heading('2. Dataset and Tools',1)
doc.add_paragraph(f'The dataset is the UCI Online Retail dataset attributed to Daqing Chen. It contains {len(raw):,} transaction-line records and eight original fields, including InvoiceNo, StockCode, Description, Quantity, InvoiceDate, UnitPrice, CustomerID and Country. The observed transaction period is {raw.InvoiceDate.min().date()} to {raw.InvoiceDate.max().date()}. The project uses Python with pandas and NumPy for preparation, scikit-learn for clustering and agreement metrics, Matplotlib/Seaborn for figures, and SQLite for SQL aggregation.')
add_figure(doc,'figure_01_workflow.png','Figure 1: End-to-end workflow from source workbook through cleaning, SQL validation, segmentation and stability testing.',6.5)
doc.add_heading('3. Data Preparation',1)
doc.add_paragraph('The raw data were processed in a documented sequence. Exact duplicate rows were removed first. Records without CustomerID were then excluded, followed by cancellation invoices identified by an InvoiceNo beginning with “C”, non-positive quantities and non-positive unit prices. TotalPrice was calculated as Quantity multiplied by UnitPrice. The order of these rules is important because invalid conditions can overlap; the waterfall reports the incremental effect of each rule in the stated sequence.')
add_table(doc,pd.DataFrame(steps))
add_figure(doc,'figure_02_cleaning_waterfall.png','Figure 2: Remaining records after each sequential cleaning rule.',6.2)
doc.add_paragraph(f'The final analysis table contains {len(clean):,} rows, {rfm.shape[0]:,} unique customers and {clean.InvoiceNo.nunique():,} distinct invoices. Total net-of-cancellation sales in the cleaned purchase-only table are £{clean.TotalPrice.sum():,.2f}. The date snapshot used for RFM recency is {snapshot.date()}, one calendar day after the final transaction date.')
add_figure(doc,'figure_03_rfm_distributions.png','Figure 3: Log1p-transformed distributions of recency, frequency and monetary values.',6.5)
doc.add_heading('4. Customer Segmentation',1)
doc.add_heading('4.1 RFM construction',2)
doc.add_paragraph('Recency is the number of calendar days between the snapshot date and a customer’s most recent valid purchase. Frequency is the number of distinct invoices per customer. Monetary is the sum of Quantity × UnitPrice for the customer. Because RFM values are strongly right-skewed, log1p transformation is applied before standardization for K-Means.')
doc.add_heading('4.2 Monetary quantile segments',2)
doc.add_paragraph('Customers are ranked by monetary value and divided into three equal-sized groups: Low Value, Medium Value and High Value. Ranking before qcut ensures that ties do not prevent three groups from being formed. Segment profiles are shown below.')
add_table(doc,seg)
add_figure(doc,'figure_04_segment_profile.png','Figure 4: Average and total monetary value by quantile segment.',6.2)
doc.add_heading('4.3 K-Means clustering',2)
doc.add_paragraph('K-Means is fitted to log1p-transformed and standardized Recency, Frequency and Monetary values. Candidate values k=2 to k=6 are evaluated using inertia and a silhouette score calculated on a reproducible sample of up to 2,500 customers. Three clusters are retained to make the unsupervised solution directly comparable with the three monetary quantile groups and to preserve interpretability; this is a design choice, not a claim that k=3 is mathematically optimal.')
add_table(doc,k_eval)
add_figure(doc,'figure_05_k_selection.png','Figure 5: K-Means inertia and sampled silhouette score across candidate cluster counts.',6.2)
add_table(doc,cluster)
add_figure(doc,'figure_06_cluster_profile.png','Figure 6: Standardized mean RFM profiles of the three K-Means clusters.',6.2)
add_figure(doc,'figure_07_cluster_scatter.png','Figure 7: Frequency–monetary distribution by K-Means cluster; both axes use logarithmic scales.',6.2)
doc.add_paragraph(f'The Adjusted Rand Index between monetary quantile labels and K-Means labels is {quantile_kmeans_ari:.4f}. The contingency table and heatmap show how customers are distributed between the two approaches. ARI is label-permutation invariant: it measures agreement between partitions rather than matching numeric cluster IDs.')
add_table(doc,ct.reset_index())
add_figure(doc,'figure_08_quantile_kmeans_heatmap.png','Figure 8: Cross-tabulation of monetary quantile segments and K-Means clusters.',6.0)
doc.add_heading('4.4 SQL aggregation and Python validation',2)
doc.add_paragraph('The cleaned transaction table is loaded into SQLite as retail_transactions. Country aggregation calculates distinct invoice counts, total quantities and sales. Customer-level RFM aggregation calculates recency, invoice frequency and monetary value. The Python and SQL implementations are compared using the same cleaned table and calendar-day recency definition. The earlier one-day discrepancy came from subtracting a timestamp that included the purchase time in Python, while SQLite compared calendar dates. A transaction made late in the day can therefore produce a different whole-day result. The final pipeline resolves this by normalizing both the snapshot and last-purchase timestamps to calendar dates in Python; the SQL expression uses date(MAX(InvoiceDate)) for the same convention.')
add_table(doc,validation)
add_figure(doc,'figure_09_sql_validation.png','Figure 9: Maximum absolute differences between the Python and SQL customer-level calculations.',6.0)
doc.add_paragraph('Key SQL queries are included in Appendix A so the aggregation logic can be inspected and reproduced.')
doc.add_heading('5. Segmentation Stability Experiments',1)
doc.add_paragraph('The Adjusted Rand Index (ARI) compares two customer partitions while correcting for agreement expected by chance. A score of 1.0 means identical partitions; a score near 0 indicates chance-level agreement; negative values are possible when agreement is below chance expectation. ARI does not require cluster labels to have the same numeric names.')
doc.add_heading('5.1 Observation-window sensitivity',2)
doc.add_paragraph(f'The common snapshot date is {snapshot.date()}. The 3-, 6- and 12-month windows begin on the snapshot date minus 3, 6 and 12 calendar months, respectively, and end immediately before the snapshot date. Each window is independently segmented using three-cluster K-Means on its active customers. For each pairwise ARI comparison, only customers with at least one valid purchase in both compared windows are included. This avoids assigning artificial zero-purchase customers to a cluster.')
add_table(doc,window_df)
add_figure(doc,'figure_10_time_window_ari.png','Figure 10: Pairwise ARI for independently fitted 3-, 6- and 12-month customer segments.',6.2)
doc.add_paragraph('The results indicate that the observation period materially affects customer membership. Lower agreement for longer gaps means that a customer’s relative RFM position can change as additional purchase history is included. The ARI values should therefore be interpreted as partition agreement on each pair’s common active-customer cohort, not as predictive accuracy.')
doc.add_heading('5.2 Cleaning-policy sensitivity',2)
doc.add_paragraph('Policy A treats only valid positive-quantity purchases as customer spending and excludes cancellation/return lines. Policy B retains non-zero return/cancellation quantities and nets their monetary values against purchases. Both policies remove exact duplicate rows, require a CustomerID and positive unit price, and use the same customer cohort. Monetary totals are divided into three quantile groups under each policy, then compared using ARI.')
add_table(doc,pd.read_csv(REPORTS/'policy_A_B_ari_results.csv'))
add_figure(doc,'figure_11_policy_comparison.png','Figure 11: Customer transitions between purchase-only Policy A and net-return Policy B segments.',6.0)
doc.add_heading('5.3 Bootstrap stability',2)
doc.add_paragraph(f'Twenty bootstrap samples are generated by sampling cleaned transaction rows with replacement, each with the same number of rows as the baseline and a fixed seed sequence (42–61). Customer monetary totals and quantile labels are recalculated for each sample. ARI is evaluated on customers present in both the baseline and bootstrap sample. The mean ARI is {bootdf.ARI_Score.mean():.4f}, with a minimum of {bootdf.ARI_Score.min():.4f} and maximum of {bootdf.ARI_Score.max():.4f} (standard deviation {bootdf.ARI_Score.std(ddof=0):.4f}).')
add_table(doc,bootdf)
add_figure(doc,'figure_12_bootstrap_ari.png','Figure 12: Distribution of ARI values across 20 bootstrap resamples; dashed line marks the mean.',6.0)
doc.add_heading('5.4 Country aggregation',2)
doc.add_paragraph(f"Country-level sales are heavily concentrated in the United Kingdom. The UK accounts for {country_sql.loc[country_sql.Country=='United Kingdom','Total_Sales'].iloc[0]/country_sql.Total_Sales.sum():.1%} of cleaned sales, so the country ranking is dominated by one market and should not be interpreted as a balanced comparison across countries. The second figure excludes the UK to make smaller markets easier to compare.")
add_figure(doc,'figure_13_country_sales.png','Figure 13: Top 10 countries by total sales.',6.2)
add_figure(doc,'figure_14_country_sales_ex_uk.png','Figure 14: Top countries by sales excluding the United Kingdom.',6.2)
doc.add_heading('6. Discussion and Business Recommendations',1)
doc.add_paragraph('The experiments show that segmentation stability depends on analytical choices. Observation-window comparisons reveal that customer groupings can shift as the time horizon changes. The policy comparison indicates how returns and cancellations affect customer monetary values and segment assignments. Bootstrap resampling provides a separate test of sensitivity to transaction sampling. These are different forms of uncertainty and should not be conflated.')
doc.add_paragraph('A retailer should select and document a standard observation window, snapshot date and return-handling policy before deploying customer segments. A 12-month window may capture more complete purchasing history, but it can also include older behaviour that is less representative of current engagement. The business should therefore compare stability and operational usefulness over a fixed review cycle, monitor segment migration, and avoid changing the window or return policy between reporting periods without recalculating and documenting the baseline. Marketing actions should be tied to interpretable RFM profiles and validated against business outcomes rather than treating cluster labels as permanent customer attributes.')
add_figure(doc,'figure_15_summary_ari.png','Figure 15: Summary of ARI results across segmentation agreement and stability experiments.',6.2)
doc.add_heading('7. Limitations',1)
doc.add_paragraph('The dataset covers a single retailer and approximately one year of activity; findings may not generalize to other retailers or later periods. CustomerID is missing for a substantial portion of raw transactions, so customer-level analysis excludes those records. The UK dominates sales (approximately 82%), making country-level comparisons highly skewed. K-Means assumes distance-based, roughly compact clusters and is sensitive to feature scaling and the selected k. The 3-cluster choice is partly driven by comparability with quantile segmentation. Bootstrap results use 20 resamples and therefore provide a useful sensitivity check rather than a complete uncertainty characterization. The time-window analysis compares active customers common to each pair of windows, so results do not describe customers who become completely inactive in one window.')
doc.add_heading('8. Conclusion',1)
doc.add_paragraph(f'The project produced a reproducible customer-level dataset of {len(clean):,} cleaned transaction lines and {rfm.shape[0]:,} customers, created monetary quantile and K-Means segments, and validated SQL summaries against Python calculations. The final results emphasize that segmentation is not independent of the observation window or transaction policy. Standardizing the snapshot date, window definition, duplicate handling and return policy is essential for consistent business reporting.')
doc.add_heading('References',1)
refs=[
'Chen, D. (2015). Online Retail [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5BW33.',
'Hubert, L., & Arabie, P. (1985). Comparing partitions. Journal of Classification, 2, 193–218. https://doi.org/10.1007/BF01908075.',
'Pedregosa, F., Varoquaux, G., Gramfort, A., et al. (2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825–2830.',
'scikit-learn developers. (2026). Clustering performance evaluation: Adjusted Rand Index and silhouette coefficient. https://scikit-learn.org/stable/modules/clustering.html.',
'scikit-learn developers. (2026). KMeans API reference. https://scikit-learn.org/stable/modules/generated/sklearn.cluster.KMeans.html.',
'Pandas development team. (2026). pandas documentation. https://pandas.pydata.org/docs/.'
]
for r in refs: doc.add_paragraph(r,style='List Number')
doc.add_heading('Appendix A. Key SQL Queries',1)
doc.add_paragraph('Country aggregation:')
p=doc.add_paragraph(); p.style='No Spacing'; p.add_run("""SELECT Country,
       COUNT(DISTINCT InvoiceNo) AS Total_Invoices,
       SUM(Quantity) AS Total_Quantity,
       ROUND(SUM(Quantity * UnitPrice), 2) AS Total_Sales
FROM retail_transactions
GROUP BY Country
ORDER BY Total_Sales DESC;""").font.name='Courier New'
doc.add_paragraph('Customer-level RFM aggregation:')
p=doc.add_paragraph(); p.style='No Spacing'; p.add_run("""WITH reference AS (
    SELECT date(MAX(InvoiceDate), '+1 day') AS snapshot_date
    FROM retail_transactions
)
SELECT CustomerID,
       CAST(julianday((SELECT snapshot_date FROM reference))
            - julianday(date(MAX(InvoiceDate))) AS INTEGER) AS Recency,
       COUNT(DISTINCT InvoiceNo) AS Frequency,
       ROUND(SUM(Quantity * UnitPrice), 2) AS Monetary
FROM retail_transactions
GROUP BY CustomerID
ORDER BY CustomerID;""").font.name='Courier New'
doc.add_heading('Appendix B. Output files',1)
doc.add_paragraph('The project ZIP includes the cleaned transaction data, customer RFM table, SQLite database, CSV result tables, figures, this report, the original exploratory notebook and a final reproducible analysis notebook.')
REPORT=ROOT/'Reports'/'Retail_Customer_Segmentation_Final_Report.docx'
doc.save(REPORT)

# Export SQL text and a full pipeline script alongside the notebook
sql_text = """-- Country-level aggregation\nSELECT Country, COUNT(DISTINCT InvoiceNo) AS Total_Invoices,\n       SUM(Quantity) AS Total_Quantity,\n       ROUND(SUM(Quantity * UnitPrice), 2) AS Total_Sales\nFROM retail_transactions\nGROUP BY Country ORDER BY Total_Sales DESC;\n\n-- Customer-level RFM aggregation\nWITH reference AS (SELECT date(MAX(InvoiceDate), '+1 day') AS snapshot_date FROM retail_transactions)\nSELECT CustomerID,\n       CAST(julianday((SELECT snapshot_date FROM reference)) - julianday(date(MAX(InvoiceDate))) AS INTEGER) AS Recency,\n       COUNT(DISTINCT InvoiceNo) AS Frequency,\n       ROUND(SUM(Quantity * UnitPrice), 2) AS Monetary\nFROM retail_transactions GROUP BY CustomerID ORDER BY CustomerID;\n"""
(REPORTS/'key_sql_queries.sql').write_text(sql_text,encoding='utf-8')

# Keep the legacy clean CSV aligned with the final cleaned table
clean.to_csv(DATA/'online_retail_clean.csv',index=False)

# Add README
readme=f'''RETAIL CUSTOMER SEGMENTATION AND SQL AGGREGATION\n\nContents\n- Data/Online Retail.xlsx: original UCI source workbook\n- Data/online_retail_clean_final.csv: cleaned dataset ({len(clean):,} rows)\n- Data/customer_rfm.csv: customer-level RFM metrics\n- Database/retail_project.db: SQLite database with retail_transactions table\n- Notebooks/01_inspect_data.ipynb: original exploratory notebook\n- Notebooks/02_final_reproducible_analysis.ipynb: core reproducible analysis notebook\n- Scripts/build_project.py: full build script for results, figures, SQL outputs and final report\n- Reports/Retail_Customer_Segmentation_Final_Report.docx: completed report\n- Reports/*.csv: cleaned results, SQL outputs and experiment tables\n- Reports/Figures/: figures used in the report\n\nMethod summary\n- Exact duplicate rows are removed first, followed by missing CustomerID, cancellations, non-positive quantity and non-positive unit price.\n- RFM snapshot date: {snapshot.date()}\n- Clean rows: {len(clean):,}; customers: {rfm.shape[0]:,}; total sales: GBP {clean.TotalPrice.sum():,.2f}.\n- K-Means uses log1p-transformed and standardized RFM with k=3, random_state=42, n_init=20.\n- Time-window ARI is calculated on customers active in both windows.\n\nTo rebuild the full report and outputs, run `python Scripts/build_project.py` from the project root (requires pandas, numpy, openpyxl, scikit-learn, matplotlib, seaborn and python-docx).\n\nBefore submission\nFill the title-page placeholders (student name, ID, programme/semester, course/instructor and submission date) in the report.\n'''
(ROOT/'README.txt').write_text(readme,encoding='utf-8')
print('COMPLETE')
print('clean rows',len(clean),'customers',len(rfm),'sales',clean.TotalPrice.sum())
print('segments',seg.to_dict('records'))
print('k metrics',k_eval.to_dict('records'))
print('quantile kmeans ARI',quantile_kmeans_ari)
print('window',window_df.to_dict('records'))
print('policy',pd.read_csv(REPORTS/'policy_A_B_ari_results.csv').to_dict('records'))
print('bootstrap',bootdf.ARI_Score.mean(),bootdf.ARI_Score.min(),bootdf.ARI_Score.max(),bootdf.ARI_Score.std(ddof=0))
print('validation',validation.to_dict('records'))
