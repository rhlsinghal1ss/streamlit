import hashlib
import os, json, time, uuid, hashlib
from contextlib import contextmanager
from datetime import date, datetime, timedelta
import numpy as np
import pandas as pd
import streamlit as st
from paths import BASE_DIR, TARGET_FILE, TARGET_LOCK
TARGET_COLUMNS = [
    'Target ID','Target Name','CSO(s)','CSO Allocation','Frequency','Start Date','End Date',
    'Metric','Product(s)','Category(s)','Target Value','Unit','Direction','Active','Created At',
    'Stopped At','Stop Reason','Notes'
]
SETTING_COLUMNS=['Key','Value']
DEFAULT_HEALTH={'Sales Pace Target':'100','Profit Margin Target':'10','Leakage Rate Limit':'3','Avg Bill Target':'0','Bills Target':'0','Quantity Target':'0'}
METRICS={
    'Sales Amount':('Amount','₹','higher'),'Quantity':('Qty','Units','higher'),'Bills':('Bills','Bills','higher'),
    'Actual Profit':('Actual Profit','₹','higher'),'Profit Margin %':('Profit Margin %','%','higher'),
    'Average Bill':('Average Bill','₹','higher'),'Profit Leakage':('Profit Leakage','₹','lower'),
    'Discount Amount':('Discount','₹','lower')
}

def _ensure_dir(): os.makedirs(BASE_DIR,exist_ok=True)

@contextmanager
def _lock(timeout=30,stale_after=300):
    _ensure_dir(); started=time.time()
    while time.time()-started<timeout:
        try:
            fd=os.open(TARGET_LOCK,os.O_CREAT|os.O_EXCL|os.O_RDWR)
            with os.fdopen(fd,'w',encoding='utf-8') as f: f.write(json.dumps({'pid':os.getpid(),'created':time.time()})); f.flush(); os.fsync(f.fileno())
            break
        except FileExistsError:
            try:
                if time.time()-os.path.getmtime(TARGET_LOCK)>stale_after: os.remove(TARGET_LOCK); continue
            except FileNotFoundError: continue
            time.sleep(.12)
    else: raise TimeoutError('Could not acquire Targets.xlsx write lock')
    try: yield
    finally:
        try: os.remove(TARGET_LOCK)
        except FileNotFoundError: pass

def initialize_targets_file():
    _ensure_dir()
    if os.path.exists(TARGET_FILE): return
    with _lock():
        if os.path.exists(TARGET_FILE): return
        with pd.ExcelWriter(TARGET_FILE,engine='openpyxl') as w:
            pd.DataFrame(columns=TARGET_COLUMNS).to_excel(w,sheet_name='Targets',index=False)
            pd.DataFrame([[k,v] for k,v in DEFAULT_HEALTH.items()],columns=SETTING_COLUMNS).to_excel(w,sheet_name='Health_Settings',index=False)

initialize_targets_file()

def _normalize_target_columns(df):
    """Normalize Targets.xlsx from current and all known legacy schemas.
    Never assume that an older workbook already has the current column names.
    """
    df = df.copy() if df is not None else pd.DataFrame()
    aliases = {
        "Target ID": ["Target ID", "ID", "TargetID"],
        "Target Name": ["Target Name", "Name", "Target"],
        "CSO(s)": ["CSO(s)", "CSOs", "CSO", "Salesman", "Salesman(s)"],
        "CSO Allocation": ["CSO Allocation", "Allocation", "Target Allocation"],
        "Frequency": ["Frequency", "Period Type", "Target Frequency"],
        "Start Date": ["Start Date", "Start", "From Date", "Effective From"],
        "End Date": ["End Date", "End", "To Date", "Effective To"],
        "Metric": ["Metric", "Target Metric", "Type"],
        "Product(s)": ["Product(s)", "Products", "Product"],
        "Category(s)": ["Category(s)", "Categories", "Category"],
        "Target Value": ["Target Value", "Target Amount", "Value", "Amount"],
        "Unit": ["Unit"],
        "Direction": ["Direction", "Success Direction"],
        "Active": ["Active", "Status"],
        "Created At": ["Created At", "Created", "Created Date"],
        "Stopped At": ["Stopped At", "Stopped", "Stopped Date"],
        "Stop Reason": ["Stop Reason", "Reason"],
        "Notes": ["Notes", "Note", "Remarks"],
    }
    normalized = pd.DataFrame(index=df.index)
    lower = {str(c).strip().lower(): c for c in df.columns}
    for target, candidates in aliases.items():
        source = None
        for c in candidates:
            if c in df.columns:
                source = c; break
            lc = c.strip().lower()
            if lc in lower:
                source = lower[lc]; break
        normalized[target] = df[source] if source is not None else ""
    if normalized.empty:
        normalized = pd.DataFrame(columns=TARGET_COLUMNS)
    # Clean scalar/string fields without converting dates to strings.
    for c in ["Target ID","Target Name","CSO(s)","CSO Allocation","Frequency","Metric","Product(s)","Category(s)","Unit","Direction","Stop Reason","Notes"]:
        normalized[c] = normalized[c].fillna("").astype(str).str.strip()
    for c in ["Start Date","End Date","Created At","Stopped At"]:
        normalized[c] = pd.to_datetime(normalized[c], errors="coerce")
    normalized["Target Value"] = pd.to_numeric(normalized["Target Value"], errors="coerce").fillna(0.0)
    # Legacy status strings are interpreted safely; blank Active means active.
    active = normalized["Active"]
    normalized["Active"] = active.astype(str).str.strip().str.lower().map({
        "true": True, "false": False, "yes": True, "no": False,
        "1": True, "0": False, "active": True, "inactive": False,
        "stopped": False, "completed": False, "completed / stopped": False,
        "": True
    }).fillna(True).astype(bool)
    normalized.loc[normalized["CSO Allocation"] == "", "CSO Allocation"] = "Per CSO"
    normalized.loc[normalized["Frequency"] == "", "Frequency"] = "Monthly"
    normalized.loc[normalized["Direction"] == "", "Direction"] = normalized["Metric"].map(lambda m: METRICS.get(m, (None,None,"higher"))[2])
    return normalized[TARGET_COLUMNS]

def load_targets():
    initialize_targets_file()
    try:
        raw = pd.read_excel(TARGET_FILE, sheet_name="Targets")
        return _normalize_target_columns(raw)
    except Exception:
        return pd.DataFrame(columns=TARGET_COLUMNS)

def save_targets(df):
    initialize_targets_file(); out=df.copy()
    for c in TARGET_COLUMNS:
        if c not in out.columns: out[c]=''
    with _lock():
        with pd.ExcelWriter(TARGET_FILE,engine='openpyxl',mode='a',if_sheet_exists='replace') as w: out[TARGET_COLUMNS].to_excel(w,sheet_name='Targets',index=False)

def load_health_settings():
    initialize_targets_file()
    try:
        df=pd.read_excel(TARGET_FILE,sheet_name='Health_Settings').fillna('')
        vals=dict(zip(df.get('Key',pd.Series(dtype=str)).astype(str),df.get('Value',pd.Series(dtype=str)).astype(str)))
        return {**DEFAULT_HEALTH,**vals}
    except Exception: return DEFAULT_HEALTH.copy()

def save_health_settings(values):
    initialize_targets_file(); merged=DEFAULT_HEALTH.copy(); merged.update({str(k):str(v) for k,v in values.items()})
    with _lock():
        with pd.ExcelWriter(TARGET_FILE,engine='openpyxl',mode='a',if_sheet_exists='replace') as w: pd.DataFrame([[k,v] for k,v in merged.items()],columns=SETTING_COLUMNS).to_excel(w,sheet_name='Health_Settings',index=False)

def _split(value):
    if value is None: return []
    s=str(value).strip()
    if not s or s.lower() in {'all','all cso','all csos','all products','all categories'}: return []
    return [x.strip() for x in s.split('|') if x.strip()]

def _join(values): return '|'.join(str(x).strip() for x in values if str(x).strip())

def _period_bounds(d,frequency,start,end):
    d=pd.Timestamp(d).date(); start=pd.Timestamp(start).date() if pd.notna(start) else date.min; end=pd.Timestamp(end).date() if pd.notna(end) else date.max
    if frequency=='Daily': p0=p1=d
    elif frequency=='Weekly': p0=d-timedelta(days=d.weekday()); p1=p0+timedelta(days=6)
    elif frequency=='Monthly': p0=d.replace(day=1); p1=(p0.replace(day=28)+timedelta(days=4)).replace(day=1)-timedelta(days=1)
    elif frequency=='Quarterly':
        m=((d.month-1)//3)*3+1; p0=date(d.year,m,1); p1=date(d.year,12,31) if m==10 else date(d.year,m+3,1)-timedelta(days=1)
    else: p0,p1=start,end
    return max(p0,start),min(p1,end)

def _target_scope_mask(df,row):
    mask=pd.Series(True,index=df.index)
    csos=_split(row.get('CSO(s)','')); products=_split(row.get('Product(s)','')); cats=_split(row.get('Category(s)',''))
    if csos: mask &= df['CSO'].isin(csos)
    if products: mask &= df['Product'].isin(products)
    if cats: mask &= df['Category'].isin(cats)
    return mask

def _metric_value(df,metric):
    if df.empty:return 0.
    if metric=='Sales Amount': return float(df['Amount'].sum())
    if metric=='Quantity': return float(df['Qty'].sum())
    if metric=='Bills': return float(df['Bill No'].nunique())
    if metric=='Actual Profit': return float(df['Actual Profit'].sum())
    if metric=='Profit Margin %':
        s=float(df['Amount'].sum()); return float(df['Actual Profit'].sum()/s*100) if s else 0.
    if metric=='Average Bill':
        b=df['Bill No'].nunique(); return float(df['Amount'].sum()/b) if b else 0.
    if metric=='Profit Leakage': return float(df['Profit Leakage'].sum())
    if metric=='Discount Amount': return float(df.get('Discount Allocated', df['Discount']).sum())
    return 0.

def _prepare_sales(sales,load_products):
    df=sales.copy() if sales is not None else pd.DataFrame()
    if df.empty:return df
    df['Date']=pd.to_datetime(df.get('Date'),errors='coerce'); df=df.dropna(subset=['Date']).copy()
    for c in ['Qty','Amount','Actual Profit','Profit Leakage','Discount']:
        if c not in df.columns: df[c]=0
        df[c]=pd.to_numeric(df[c],errors='coerce').fillna(0)
    for c in ['Bill No','CSO','Product']:
        if c not in df.columns: df[c]=''
        df[c]=df[c].fillna('').astype(str).str.strip()
    existing_cat=df['Category'].fillna('').astype(str).str.strip() if 'Category' in df.columns else pd.Series('',index=df.index)
    df['Category']=existing_cat
    try:
        pm=load_products(active_only=False).copy()
        if not pm.empty and 'Product' in pm.columns:
            pm['Product']=pm['Product'].fillna('').astype(str).str.strip()
            if 'Category' not in pm.columns:
                pm['Category'] = ''
            pm['Category']=pm['Category'].fillna('').astype(str).str.strip()
            pm=pm[['Product','Category']].drop_duplicates('Product')
            df=df.drop(columns=['Category'],errors='ignore').merge(pm,on='Product',how='left')
    except Exception: pass
    df['Category']=df['Category'].fillna('').replace('','Uncategorized')
    # The billing schema stores the bill-level discount on every product row.
    # Allocate it proportionally across lines before product/category filters so
    # target calculations do not multiply the same bill discount by its row count.
    bill_amount = df.groupby('Bill No')['Amount'].transform('sum')
    bill_discount = df.groupby('Bill No')['Discount'].transform('max')
    df['Discount Allocated'] = (df['Amount'] / bill_amount.where(bill_amount.ne(0), 1)) * bill_discount
    return df

def _active_for_date(row,d):
    start=pd.Timestamp(row['Start Date']).date() if pd.notna(row['Start Date']) else date.min
    end=pd.Timestamp(row['End Date']).date() if pd.notna(row['End Date']) else date.max
    stopped=pd.Timestamp(row['Stopped At']).date() if pd.notna(row['Stopped At']) else end
    return start<=d<=min(end,stopped)

def _cso_targets(row):
    csos=_split(row.get('CSO(s)','')); return csos

def _evaluate_one(row,sales,selected_date,cso=None):
    d=pd.Timestamp(selected_date).date(); bounds=_period_bounds(d,str(row.get('Frequency','Monthly')),row.get('Start Date'),row.get('End Date')); p0=bounds[0]; p1=bounds[1]
    if p0>p1:return None
    if pd.notna(row.get('Stopped At')): p1=min(p1,pd.Timestamp(row['Stopped At']).date())
    if p1<p0:return None
    q=sales[(sales['Date'].dt.date>=p0)&(sales['Date'].dt.date<=p1)].copy()
    if cso is not None:q=q[q['CSO']==cso]
    else:q=q[_target_scope_mask(q,row)]
    metric=str(row.get('Metric','Sales Amount')); achieved=_metric_value(q,metric); target=float(row.get('Target Value',0) or 0); direction=str(row.get('Direction','higher')).lower()
    progress=achieved/target*100 if target else 0
    if direction=='lower':
        good=achieved<=target; remaining=max(0.,achieved-target); progress=100. if good else max(0.,target/max(achieved,.01)*100)
    else: good=achieved>=target; remaining=max(0.,target-achieved)
    elapsed=max(1,(min(d,p1)-p0).days+1); remaining_days=max(1,(p1-d).days+1)
    return {'Target ID':row['Target ID'],'Target Name':row['Target Name'],'CSO(s)':row['CSO(s)'],'CSO':cso or ('Combined' if row.get('CSO Allocation')=='Combined' else 'All CSOs'),'Allocation':row.get('CSO Allocation','Per CSO'),'Frequency':row['Frequency'],'Metric':metric,'Unit':row['Unit'],'Target':target,'Achieved':achieved,'Remaining':remaining,'Progress %':min(100.,progress),'Required / Day':remaining/remaining_days if direction!='lower' else 0,'Run Rate / Day':achieved/elapsed,'Period Start':p0,'Period End':p1,'Status':'Achieved' if good else ('On Track' if progress>=70 else 'Needs Action'),'Direction':direction,'Product(s)':row['Product(s)'],'Category(s)':row['Category(s)']}

def _evaluate_target(row,sales,selected_date,all_csos=None):
    alloc=str(row.get('CSO Allocation','Per CSO'))
    csos=_cso_targets(row)
    if str(row.get('CSO(s)','')).strip().upper()=='ALL': csos=list(all_csos or [])
    if alloc=='Per CSO' and csos:
        # One target plan creates an independent target for each selected CSO. This is the key semantic for "8L All CSOs".
        results=[_evaluate_one(row,sales,selected_date,c) for c in csos]
        return results
    return [_evaluate_one(row,sales,selected_date,None)]

def _fmt(v,u):
    if u=='₹': return f'₹ {float(v):,.0f}'
    if u=='%': return f'{float(v):,.2f}%'
    return f'{float(v):,.0f}'

def _card(st,title,value,subtitle,accent='#2563eb'):
    html=f'''<div style="min-height:125px;padding:17px 18px;border-radius:19px;color:#fff;background:linear-gradient(145deg,{accent},#172554 58%,#0b1638);border:1px solid rgba(255,255,255,.18);box-shadow:0 11px 24px rgba(15,23,42,.22),inset 0 1px 0 rgba(255,255,255,.22);overflow:hidden"><div style="font-size:13px;font-weight:800">{title}</div><div style="font-size:24px;font-weight:900;margin-top:15px;line-height:1.15;overflow-wrap:anywhere">{value}</div><div style="font-size:11px;opacity:.76;margin-top:8px">{subtitle}</div></div>'''
    try: st.html(html)
    except Exception: st.markdown(html,unsafe_allow_html=True)

def _audit(fn,action,details=''):
    if fn:
        try: fn(action,'Targets',details=details)
        except Exception: pass

def _planner(st,sales,load_products,load_cso,audit_fn):
    st.subheader('🎯 Target Planner'); st.caption('Every target is an independent rule. Multiple targets can run simultaneously.')
    c1,c2=st.columns([1.4,1])
    with c1:name=st.text_input('Target Name',placeholder='e.g. September CSO Sales Target')
    with c2:frequency=st.selectbox('Frequency',['Daily','Weekly','Monthly','Quarterly','Custom'])
    c3,c4,c5=st.columns(3)
    with c3:start=st.date_input('Start Date',date.today(),key='target_start')
    with c4:end=st.date_input('End Date',date.today()+timedelta(days=30),key='target_end')
    with c5:metric=st.selectbox('Target Metric',list(METRICS.keys()))
    csodf=load_cso(active_only=True); prodf=load_products(active_only=True)
    csos=sorted(csodf.get('CSO Name',pd.Series(dtype=str)).astype(str).str.strip().tolist()); products=sorted(prodf.get('Product',pd.Series(dtype=str)).astype(str).str.strip().tolist()); cats=sorted(prodf.get('Category',pd.Series(dtype=str)).fillna('').astype(str).str.strip().replace('','Uncategorized').unique().tolist())
    st.markdown('#### CSO Target Allocation')
    allocation=st.radio('When more than one CSO is selected, how should the target value work?', ['Per CSO','Combined'], horizontal=True, help='Per CSO means ₹8,00,000 with All CSOs creates ₹8,00,000 for EACH CSO. Combined means ₹8,00,000 is shared across all selected CSOs.')
    all_csos=st.checkbox('All active CSOs',False,key='target_all_csos_v2'); selected_csos=st.multiselect('CSO(s)',csos,disabled=all_csos,key='target_csos_v2')
    a,b=st.columns(2)
    with a:
        all_products=st.checkbox('All products',True,key='target_all_products_v2'); selected_products=st.multiselect('Product(s)',products,disabled=all_products,key='target_products_v2')
    with b:
        all_categories=st.checkbox('All categories',True,key='target_all_categories_v2'); selected_categories=st.multiselect('Category(s)',cats,disabled=all_categories,key='target_categories_v2')
    unit=METRICS[metric][1]; default_dir=METRICS[metric][2]
    x,y,z=st.columns(3)
    with x:target_value=st.number_input(f'Target Value ({unit})',min_value=0.,value=800000. if metric=='Sales Amount' else 100.,step=100. if unit=='₹' else 1.)
    with y:direction=st.selectbox('Success Direction',['Higher is better','Lower is better'],index=0 if default_dir=='higher' else 1)
    with z:notes=st.text_input('Notes (optional)')
    if st.button('➕ Create Target',type='primary',use_container_width=True):
        if not name.strip(): st.error('Target Name is required.')
        elif start>end: st.error('Start Date cannot be after End Date.')
        elif target_value<=0: st.error('Target Value must be greater than zero.')
        elif not all_csos and not selected_csos: st.error('Select at least one CSO or enable All active CSOs.')
        elif not all_products and not selected_products: st.error('Select at least one product or enable All products.')
        elif not all_categories and not selected_categories: st.error('Select at least one category or enable All categories.')
        else:
            tid=f"TGT-{datetime.now():%Y%m%d%H%M%S}-{uuid.uuid4().hex[:4].upper()}"
            row={'Target ID':tid,'Target Name':name.strip(),'CSO(s)':'ALL' if all_csos else _join(selected_csos),'CSO Allocation':allocation,'Frequency':frequency,'Start Date':start,'End Date':end,'Metric':metric,'Product(s)':'ALL' if all_products else _join(selected_products),'Category(s)':'ALL' if all_categories else _join(selected_categories),'Target Value':float(target_value),'Unit':unit,'Direction':'higher' if direction.startswith('Higher') else 'lower','Active':True,'Created At':datetime.now(),'Stopped At':'','Stop Reason':'','Notes':notes.strip()}
            df=load_targets(); save_targets(pd.concat([df,pd.DataFrame([row])],ignore_index=True)); _audit(audit_fn,'CREATE_TARGET',f'{tid} | {name.strip()} | {allocation}'); st.success(f'Target created: {name.strip()}'); st.rerun()
    st.divider(); st.markdown('### Target History — New, Current & Old')
    _target_history_table(st,load_targets())

def _target_history_table(st,df):
    if df.empty: st.info('No targets planned yet.'); return
    v=df.copy(); today=date.today(); v['Status']=v.apply(lambda r: ('🔵 Scheduled' if r['Active'] and pd.notna(r['Start Date']) and r['Start Date'].date()>today else ('🟢 Active' if r['Active'] and _active_for_date(r,today) else ('⏹ Stopped' if pd.notna(r['Stopped At']) else ('⚪ Expired' if pd.notna(r['End Date']) and r['End Date'].date()<today else '⚪ Inactive')))),axis=1); v['Period']=v['Start Date'].dt.strftime('%d-%b-%Y').fillna('')+' → '+v['End Date'].dt.strftime('%d-%b-%Y').fillna(''); v['Allocation']=v['CSO Allocation'].replace('','Per CSO')
    cols=['Target Name','CSO(s)','Allocation','Frequency','Period','Metric','Target Value','Unit','Status','Created At','Stopped At','Stop Reason']
    # IMPORTANT: sort the full normalized frame BEFORE selecting display columns.
    # Sorting v[cols] by Start Date previously caused KeyError because Start Date
    # was intentionally not part of the visible table.
    sort_cols=[c for c in ['Start Date','Created At'] if c in v.columns]
    if sort_cols:
        v=v.sort_values(sort_cols,ascending=[False]*len(sort_cols),na_position='last')
    st.dataframe(v[cols],use_container_width=True,hide_index=True)

def _get_all_cso_names(load_cso):
    try:
        c=load_cso(active_only=True)
    except TypeError:
        c=load_cso()
    if c is None or c.empty: return []
    col='CSO Name' if 'CSO Name' in c.columns else ('CSO' if 'CSO' in c.columns else None)
    if not col: return []
    return sorted(c[col].dropna().astype(str).str.strip().loc[lambda x:x!=''].unique().tolist())

def _target_lifecycle(row, sales_df, today):
    """Return Current/Future/Completed/Expired/Stopped using the target's own period."""
    if pd.notna(row.get('Stopped At')):
        return 'Stopped'
    start = pd.Timestamp(row.get('Start Date')).date() if pd.notna(row.get('Start Date')) else date.min
    end = pd.Timestamp(row.get('End Date')).date() if pd.notna(row.get('End Date')) else date.max
    if start > today:
        return 'Future / Scheduled'
    eval_date = min(today, end)
    all_csos = []
    # Dashboard caller supplies all CSOs through _evaluate_target; this helper only
    # needs the normalized row and sales data. It classifies completion later.
    return 'Current / Active' if end >= today else 'Expired'


def _plan_status(row, sales_df, today, all_csos):
    if pd.notna(row.get('Stopped At')):
        return 'Stopped'
    start = pd.Timestamp(row.get('Start Date')).date() if pd.notna(row.get('Start Date')) else date.min
    end = pd.Timestamp(row.get('End Date')).date() if pd.notna(row.get('End Date')) else date.max
    if start > today:
        return 'Future / Scheduled'
    asof = today if end >= today else end
    vals = [x for x in _evaluate_target(row, sales_df, asof, all_csos=all_csos) if x]
    if vals:
        direction = str(row.get('Direction','higher')).lower()
        if direction == 'lower':
            achieved = all(float(x['Achieved']) <= float(x['Target']) for x in vals if float(x['Target']) >= 0)
        else:
            achieved = all(float(x['Achieved']) >= float(x['Target']) for x in vals if float(x['Target']) >= 0)
        if achieved and end < today:
            return 'Completed'
        if achieved and end >= today:
            return 'Completed'
    return 'Current / Active' if end >= today else 'Expired'


def _dashboard(st,sales,load_products,load_cso,selected_date,audit_fn=None):
    st.subheader('📈 Target Dashboard')
    df=_prepare_sales(sales,load_products); targets=load_targets()
    if targets.empty:
        st.info('No targets have been planned. Create one in Target Planner.')
        return
    all_csos=_get_all_cso_names(load_cso)
    today=selected_date

    # Keep target plans as single records. Status controls visibility of the plan.
    status_options=['All Targets','Current / Active','Completed','Stopped','Expired','Future / Scheduled']
    lifecycle_filter=st.selectbox('Target Status',status_options,index=0,key='target_lifecycle_filter')
    records=[]
    for _,row in targets.iterrows():
        status=_plan_status(row,df,today,all_csos)
        if lifecycle_filter!='All Targets' and status!=lifecycle_filter:
            continue
        # Historical targets are evaluated at their end date; current/future targets at selected date.
        start=pd.Timestamp(row.get('Start Date')).date() if pd.notna(row.get('Start Date')) else date.min
        end=pd.Timestamp(row.get('End Date')).date() if pd.notna(row.get('End Date')) else date.max
        eval_date=min(today,end) if end < today else today
        vals=[x for x in _evaluate_target(row,df,eval_date,all_csos=all_csos) if x]
        if vals:
            records.append((str(row['Target ID']),row,vals,status))
    if not records:
        st.info('No target plans match this status/date selection.')
        return

    plan_options=[(tid,f"{row['Target Name']}  ·  {row['Metric']}  ·  {status}") for tid,row,vals,status in records]
    selected_tid=st.selectbox('Select target plan', [x[0] for x in plan_options], format_func=lambda x:dict(plan_options).get(x,x), key='target_plan_select')
    _,base,vals,status=next(x for x in records if x[0]==selected_tid)
    overall_target=sum(float(x['Target']) for x in vals) if str(base.get('CSO Allocation'))=='Per CSO' else float(vals[0]['Target'])
    overall_achieved=sum(float(x['Achieved']) for x in vals) if str(base.get('CSO Allocation'))=='Per CSO' else float(vals[0]['Achieved'])
    overall_remaining=max(0,overall_target-overall_achieved)
    overall_progress=min(100,overall_achieved/overall_target*100) if overall_target else 0

    c=st.columns(4)
    with c[0]: _card(st,'🎯 Target Plans',f'{len(records):,}',f'{lifecycle_filter}','#2563eb')
    with c[1]: _card(st,'👥 CSOs Covered',f'{len(vals):,}','For selected target plan','#0891b2')
    with c[2]: _card(st,'📈 Overall Progress',f'{overall_progress:.1f}%','Selected target plan','#7c3aed')
    with c[3]: _card(st,'💰 Remaining',_fmt(overall_remaining,base['Unit']),'Across selected plan','#dc2626')

    st.markdown(f"### 🎯 {base['Target Name']}")
    st.caption(f"{status} · {base['Frequency']} · {base['Metric']} · {base['Start Date'].strftime('%d-%b-%Y') if pd.notna(base['Start Date']) else '—'} → {base['End Date'].strftime('%d-%b-%Y') if pd.notna(base['End Date']) else '—'} · Allocation: {base['CSO Allocation']}")

    import plotly.graph_objects as go
    cols=st.columns(min(4,max(1,len(vals))))
    for i,r in enumerate(vals):
        done=min(100.,float(r['Progress %'])); rem=max(0.,100.-done)
        with cols[i % len(cols)]:
            fig=go.Figure(go.Pie(labels=['Completed','Remaining'],values=[done,rem],hole=.68,textinfo='none'))
            fig.update_layout(showlegend=False,height=250,margin=dict(l=5,r=5,t=5,b=5),annotations=[dict(text=f'{done:.0f}%',x=.5,y=.5,font_size=23,showarrow=False)])
            raw_key=f"{base.get('Target ID','target')}|{i}|{r.get('CSO','CSO')}"
            safe_key='target_progress_'+hashlib.md5(raw_key.encode('utf-8')).hexdigest()
            st.plotly_chart(fig,use_container_width=True,config={'displayModeBar':False},key=safe_key)
            st.markdown(f"**{r['CSO']}**")
            st.caption(f"Target {_fmt(r['Target'],r['Unit'])} · Achieved {_fmt(r['Achieved'],r['Unit'])}")
            st.caption(f"Remaining {_fmt(r['Remaining'],r['Unit'])} · Required/day {_fmt(r['Required / Day'],r['Unit'])}")
            st.progress(done/100)

    st.markdown('### 📋 Selected Target — Detailed Progress')
    disp=pd.DataFrame(vals)[['CSO','Metric','Target','Achieved','Remaining','Progress %','Required / Day','Run Rate / Day','Period Start','Period End','Status']].copy()
    unit=base['Unit']
    for col in ['Target','Achieved','Remaining','Required / Day','Run Rate / Day']:
        disp[col]=disp[col].astype(float).map(lambda x,u=unit:_fmt(x,u))
    disp['Progress %']=pd.to_numeric(disp['Progress %'],errors='coerce').fillna(0).map(lambda x:f'{x:.1f}%')
    st.dataframe(disp,use_container_width=True,hide_index=True)

    st.markdown('### 🧭 Effort Required')
    for r in sorted(vals,key=lambda x:float(x['Progress %'])):
        st.markdown(f"**{r['CSO']}** · {r['Progress %']:.1f}% · Remaining **{_fmt(r['Remaining'],r['Unit'])}** · Required/day **{_fmt(r['Required / Day'],r['Unit'])}** · Run rate **{_fmt(r['Run Rate / Day'],r['Unit'])}/day**")

def get_current_target_snapshot(sales,load_products,load_cso,selected_date=None):
    """Small, UI-neutral summary for Home. One row per target plan, not per CSO."""
    d=selected_date or date.today(); sales_df=_prepare_sales(sales,load_products); targets=load_targets(); all_csos=_get_all_cso_names(load_cso); rows=[]
    for _,row in targets.iterrows():
        if not _active_for_date(row,d): continue
        vals=[x for x in _evaluate_target(row,sales_df,d,all_csos=all_csos) if x]
        if not vals: continue
        t=sum(float(x['Target']) for x in vals) if str(row.get('CSO Allocation'))=='Per CSO' else float(vals[0]['Target'])
        a=sum(float(x['Achieved']) for x in vals) if str(row.get('CSO Allocation'))=='Per CSO' else float(vals[0]['Achieved'])
        rows.append({'Target ID':row['Target ID'],'Target Name':row['Target Name'],'Metric':row['Metric'],'Target':t,'Achieved':a,'Remaining':max(0,t-a),'Progress %':min(100,a/t*100) if t else 0,'CSOs':len(vals),'Unit':row['Unit']})
    return pd.DataFrame(rows)

def _history(st,sales,load_products):
    st.subheader('🗂 Target History & Comprehensive View')
    df=_prepare_sales(sales,load_products); targets=load_targets()
    if targets.empty: st.info('No targets found.'); return
    mode=st.radio('Show', ['All targets','Current / Active','Past / Stopped','Future / Scheduled'],horizontal=True,key='target_history_mode')
    today=date.today()
    if mode=='Current / Active': targets=targets[targets['Active'] & targets.apply(lambda r:_active_for_date(r,today),axis=1)]
    elif mode=='Past / Stopped': targets=targets[(~targets['Active']) | (targets['End Date'].notna() & (targets['End Date'].dt.date<today))]
    elif mode=='Future / Scheduled': targets=targets[targets['Active'] & targets['Start Date'].notna() & (targets['Start Date'].dt.date>today)]
    if targets.empty: st.info('No targets in this view.'); return
    rows=[]
    for _,row in targets.iterrows():
        for d in [today]:
            vals=_evaluate_target(row,df,d) if _active_for_date(row,d) else []
            if vals:
                for r in vals: rows.append(r)
            else:
                rows.append({'Target ID':row['Target ID'],'Target Name':row['Target Name'],'CSO': 'All CSOs' if row['CSO(s)']=='ALL' else row['CSO(s)'],'Allocation':row.get('CSO Allocation','Per CSO'),'Frequency':row['Frequency'],'Metric':row['Metric'],'Target':float(row['Target Value']),'Achieved':0.,'Remaining':float(row['Target Value']),'Progress %':0.,'Required / Day':0.,'Run Rate / Day':0.,'Period Start':pd.Timestamp(row['Start Date']).date() if pd.notna(row['Start Date']) else None,'Period End':pd.Timestamp(row['End Date']).date() if pd.notna(row['End Date']) else None,'Status':'Scheduled' if pd.Timestamp(row['Start Date']).date()>today else 'Past / Stopped'})
    if rows:
        hv=pd.DataFrame(rows); st.dataframe(hv,use_container_width=True,hide_index=True)
    st.markdown('### Full Target Register')
    _target_history_table(st,targets)

def _edit_target(st,load_products,load_cso,audit_fn):
    st.subheader('✏️ Edit Target')
    df=load_targets()
    if df.empty: st.info('No targets available to edit.'); return
    options=df['Target ID'].astype(str).tolist()
    selected=st.selectbox('Select target plan',options,format_func=lambda x:f"{x} — {df.loc[df['Target ID'].astype(str)==x,'Target Name'].iloc[0]}",key='edit_target_id')
    idx=df.index[df['Target ID'].astype(str)==selected][0]; row=df.loc[idx]
    name=st.text_input('Target Name',str(row['Target Name']),key='edit_target_name')
    c1,c2,c3=st.columns(3)
    with c1: start=st.date_input('Start Date',pd.Timestamp(row['Start Date']).date() if pd.notna(row['Start Date']) else date.today(),key='edit_start')
    with c2: end=st.date_input('End Date',pd.Timestamp(row['End Date']).date() if pd.notna(row['End Date']) else date.today(),key='edit_end')
    with c3: freq=st.selectbox('Frequency',['Daily','Weekly','Monthly','Quarterly','Custom'],index=max(0,['Daily','Weekly','Monthly','Quarterly','Custom'].index(str(row['Frequency'])) if str(row['Frequency']) in ['Daily','Weekly','Monthly','Quarterly','Custom'] else 2),key='edit_freq')
    c4,c5=st.columns(2)
    metrics=list(METRICS.keys()); metric=st.selectbox('Metric',metrics,index=metrics.index(str(row['Metric'])) if str(row['Metric']) in metrics else 0,key='edit_metric')
    with c4: allocation=st.selectbox('CSO Allocation',['Per CSO','Combined'],index=0 if str(row['CSO Allocation'])!='Combined' else 1,key='edit_alloc')
    with c5: value=st.number_input(f"Target Value ({METRICS[metric][1]})",min_value=0.,value=float(row['Target Value']),step=100. if METRICS[metric][1]=='₹' else 1.,key='edit_value')
    if st.button('💾 Save Target Changes',type='primary'):
        if start>end: st.error('Start Date cannot be after End Date.'); return
        if value<=0: st.error('Target Value must be greater than zero.'); return
        df.loc[idx,'Target Name']=name.strip() or row['Target Name']; df.loc[idx,'Start Date']=pd.Timestamp(start); df.loc[idx,'End Date']=pd.Timestamp(end); df.loc[idx,'Frequency']=freq; df.loc[idx,'Metric']=metric; df.loc[idx,'Unit']=METRICS[metric][1]; df.loc[idx,'Direction']=METRICS[metric][2]; df.loc[idx,'CSO Allocation']=allocation; df.loc[idx,'Target Value']=float(value)
        save_targets(df); _audit(audit_fn,'EDIT_TARGET',f'{selected} | {name.strip()}'); st.success('Target updated.'); st.rerun()

def _stop_targets(st,audit_fn):
    df=load_targets(); active=df[df['Active']]
    if active.empty: st.info('No active targets to stop.'); return
    selected=st.selectbox('Target to stop',active['Target ID'].tolist(),format_func=lambda x:f"{x} — {active.loc[active['Target ID']==x,'Target Name'].iloc[0]}")
    reason=st.text_input('Stop reason')
    if st.button('⏹ Stop Selected Target',type='secondary'):
        idx=df.index[df['Target ID'].astype(str)==str(selected)]
        if len(idx):
            i=idx[0]; df.loc[i,'Active']=False; df.loc[i,'Stopped At']=datetime.now(); df.loc[i,'Stop Reason']=reason.strip() or 'Stopped by administrator'; save_targets(df); _audit(audit_fn,'STOP_TARGET',f'{selected} | {reason.strip()}'); st.success('Target stopped. History has been preserved.'); st.rerun()

def _settings(st,audit_fn):
    st.subheader('🎛 Business Health Targets'); st.caption('Customize the thresholds used by Home Business Health.')
    cur=load_health_settings(); c=st.columns(3)
    with c[0]: sales=st.number_input('Sales Pace Target (% of 30-day average)',min_value=1.,value=float(cur.get('Sales Pace Target',100)),step=1.)
    with c[1]: margin=st.number_input('Profit Margin Target (%)',min_value=0.,value=float(cur.get('Profit Margin Target',10)),step=.5)
    with c[2]: leakage=st.number_input('Leakage Rate Limit (%)',min_value=0.,value=float(cur.get('Leakage Rate Limit',3)),step=.5)
    c2=st.columns(3)
    with c2[0]: avg=st.number_input('Average Bill Target (₹)',min_value=0.,value=float(cur.get('Avg Bill Target',0)),step=100.)
    with c2[1]: bills=st.number_input('Bills Target',min_value=0.,value=float(cur.get('Bills Target',0)),step=1.)
    with c2[2]: qty=st.number_input('Quantity Target',min_value=0.,value=float(cur.get('Quantity Target',0)),step=1.)
    if st.button('💾 Save Business Health Targets',type='primary'):
        save_health_settings({'Sales Pace Target':sales,'Profit Margin Target':margin,'Leakage Rate Limit':leakage,'Avg Bill Target':avg,'Bills Target':bills,'Quantity Target':qty}); _audit(audit_fn,'UPDATE_HEALTH_TARGETS','Home Business Health thresholds updated'); st.success('Business Health targets saved.'); st.rerun()

def render_targets(st,sales,load_products,load_cso,selected_date=None,can_manage=False,audit_fn=None):
    initialize_targets_file(); selected_date=selected_date or date.today(); st.title('🎯 Targets')
    if can_manage:
        tabs=st.tabs(['📈 Dashboard','🎯 Target Planner','✏️ Edit Target','🗂 History','⏹ Stop Target','🎛 Health Targets'])
    else: tabs=st.tabs(['📈 Dashboard','🗂 History'])
    with tabs[0]: _dashboard(st,sales,load_products,load_cso,selected_date,audit_fn)
    with tabs[1] if not can_manage else tabs[3]: _history(st,sales,load_products)
    if can_manage:
        with tabs[1]: _planner(st,sales,load_products,load_cso,audit_fn)
        with tabs[2]: _edit_target(st,load_products,load_cso,audit_fn)
        with tabs[4]: _stop_targets(st,audit_fn)
        with tabs[5]: _settings(st,audit_fn)
