import pandas as pd
import numpy as np
from datetime import date, datetime, timedelta
from targets import load_health_settings, get_current_target_snapshot, _fmt


def _money(v):
    try:
        return f"₹ {float(v):,.0f}"
    except Exception:
        return "₹ 0"


def _card(st, icon, title, value, subtitle, accent, compact=False):
    size = "23px" if not compact else "21px"
    html = f'''<div style="min-height:132px;box-sizing:border-box;padding:18px 19px;border-radius:19px;color:#fff;background:linear-gradient(145deg,{accent} 0%,#1e3a8a 62%,#0b1638 100%);border:1px solid rgba(255,255,255,.20);box-shadow:0 12px 25px rgba(15,23,42,.24),inset 0 1px 0 rgba(255,255,255,.24),inset 0 -10px 22px rgba(0,0,0,.16);position:relative;overflow:hidden">
<div style="position:absolute;right:-34px;top:-40px;width:125px;height:125px;border-radius:50%;background:radial-gradient(circle,rgba(255,255,255,.20),rgba(255,255,255,0) 68%)"></div>
<div style="font-weight:800;font-size:14px;position:relative">{icon}&nbsp; {title}</div>
<div style="font-size:{size};font-weight:900;line-height:1.18;margin-top:17px;overflow-wrap:anywhere;word-break:break-word;position:relative">{value}</div>
<div style="font-size:11px;opacity:.78;margin-top:9px;position:relative">{subtitle}</div></div>'''
    try:
        st.html(html)
    except Exception:
        st.markdown(html, unsafe_allow_html=True)


def _clock(st):
    clock_html = '''<!doctype html><html><body style="margin:0;background:transparent;font-family:Arial,sans-serif">
<div id="clock" style="text-align:right;font-weight:900;font-size:22px;color:#0f172a"></div>
<div id="sub" style="text-align:right;font-size:12px;color:#64748b;margin-top:3px"></div>
<script>
function tick(){const d=new Date(); document.getElementById('clock').textContent=d.toLocaleTimeString([], {hour:'2-digit',minute:'2-digit',second:'2-digit'}); document.getElementById('sub').textContent=d.toLocaleDateString([], {weekday:'long',year:'numeric',month:'short',day:'numeric'});}
tick(); setInterval(tick,1000);
</script></body></html>'''
    st.components.v1.html(clock_html, height=62, scrolling=False)


def _header(st, selected):
    left, right = st.columns([2.8, 1.2], gap='large')
    with left:
        st.html('''<div style="padding:22px 26px;border-radius:22px;background:linear-gradient(135deg,#0b1220 0%,#172554 52%,#2563eb 100%);color:#fff;box-shadow:0 14px 30px rgba(15,23,42,.22)"><div style="font-size:31px;font-weight:900;letter-spacing:-.4px">G.R. Traders</div><div style="font-size:17px;margin-top:3px;font-weight:650">Business Command Center</div><div style="font-size:12px;opacity:.76;margin-top:7px">Sales • Profit • Pricing • Team • Daily decisions</div></div>''')
    with right:
        label = 'TODAY' if selected == date.today() else selected.strftime('%d %b %Y').upper()
        st.html(f'''<div style="text-align:right;padding:7px 4px 3px"><div style="font-size:11px;font-weight:900;color:#64748b;letter-spacing:1.4px">VIEWING</div><div style="font-size:24px;font-weight:900;color:#0f172a;margin-top:2px">{label}</div></div>''')
        _clock(st)
        new_date = st.date_input('📅 Change date', value=selected, key='home_date_picker', label_visibility='collapsed')
        if new_date != selected:
            st.session_state.home_selected_date = new_date
            st.rerun()


def _future_quote(st, selected):
    quotes = [
        ("🌅 The best businesses are built one disciplined day at a time.", "Plan today. Execute tomorrow. Win consistently."),
        ("🚀 Your next strong sales day is being prepared today.", "Small improvements in every bill become big results."),
        ("🎯 Focus on the numbers you can influence.", "Better pricing, better execution, better profit."),
        ("💡 A quiet day is still a planning day.", "Use the time to prepare for the next opportunity."),
        ("🏆 Great results are rarely accidental.", "Consistency turns ordinary days into exceptional months."),
    ]
    idx = selected.toordinal() % len(quotes)
    q, sub = quotes[idx]
    st.html(f'''<div style="margin-top:18px;padding:34px 30px;border-radius:24px;background:linear-gradient(135deg,#0f172a,#1e3a8a 55%,#2563eb);color:#fff;box-shadow:0 15px 32px rgba(15,23,42,.20);text-align:center"><div style="font-size:25px;font-weight:900;line-height:1.3">{q}</div><div style="font-size:14px;opacity:.82;margin-top:12px">{sub}</div><div style="font-size:11px;opacity:.55;margin-top:20px">Future planning view • {selected:%d %b %Y}</div></div>''')


def _gauge(st, title, value, target, direction='higher', accent='#2563eb', unit=''):
    # Business meaning is explicit: current value vs a stated baseline/target.
    value = float(value or 0); target = float(target or 0)
    if direction == 'lower':
        score = 100 if value <= target else max(0, 100 - ((value-target)/max(target, 0.01))*100)
    else:
        score = min(100, max(0, value/max(target, 0.01)*100))
    status = 'On track' if score >= 90 else ('Watch' if score >= 70 else 'Needs attention')
    html = f'''<div style="background:linear-gradient(145deg,#ffffff,#eef4ff);border:1px solid #dbe3f0;border-radius:20px;padding:16px 18px;box-shadow:0 9px 20px rgba(15,23,42,.10)">
<div style="display:flex;justify-content:space-between;gap:8px"><div style="font-weight:900;color:#0f172a">{title}</div><div style="font-size:11px;font-weight:800;color:{accent}">{status}</div></div>
<div style="height:11px;background:#e5e7eb;border-radius:999px;margin-top:15px;overflow:hidden;box-shadow:inset 0 2px 4px rgba(15,23,42,.10)"><div style="height:100%;width:{score:.1f}%;background:linear-gradient(90deg,{accent},#60a5fa);border-radius:999px"></div></div>
<div style="display:flex;justify-content:space-between;margin-top:9px;font-size:12px;color:#64748b"><span>Current: <b style="color:#0f172a">{value:,.1f}{unit}</b></span><span>Target: <b style="color:#0f172a">{target:,.1f}{unit}</b></span></div></div>'''
    st.html(html)


def _prepare_sales(sales):
    df = sales.copy() if sales is not None else pd.DataFrame()
    if df.empty:
        return df
    df['Date'] = pd.to_datetime(df.get('Date'), errors='coerce')
    df = df.dropna(subset=['Date']).copy()
    for c in ['Qty','Amount','Expected Profit','Actual Profit','Profit Leakage']:
        if c not in df.columns: df[c] = 0
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)
    for c in ['CSO','Product','Bill No','Category']:
        if c not in df.columns: df[c] = 'Uncategorized' if c == 'Category' else ''
        df[c] = df[c].fillna('').astype(str)
        if c == 'Category': df[c] = df[c].replace('', 'Uncategorized')
    if 'Created At' in df.columns:
        df['Created At'] = pd.to_datetime(df['Created At'], errors='coerce')
    return df


def _bill_summary(df, selected=None, limit=10):
    x = df.copy()
    if selected is not None:
        x = x[x['Date'].dt.date <= selected]
    if x.empty:
        return pd.DataFrame(columns=['Bill No','Date','CSO','Amount','Qty','Leakage'])
    # Created At is the best recency signal. Date is the fallback.
    x['_sort'] = x['Created At'] if 'Created At' in x.columns else x['Date']
    x['_sort'] = x['_sort'].fillna(x['Date'])
    out = x.sort_values('_sort', ascending=False).groupby('Bill No', as_index=False).agg(
        Date=('Date','max'), CSO=('CSO','first'), Amount=('Amount','sum'), Qty=('Qty','sum'),
        Leakage=('Profit Leakage','sum'), SortKey=('_sort','max')
    ).sort_values('SortKey', ascending=False).head(limit)
    out['Date'] = out['Date'].dt.strftime('%d-%b-%Y')
    return out.drop(columns=['SortKey'])


def render_dashboard(st, sales, can_edit=True, load_products=None, load_cso=None):
    if 'home_selected_date' not in st.session_state:
        st.session_state.home_selected_date = date.today()
    selected = st.session_state.home_selected_date

    _header(st, selected)

    df = _prepare_sales(sales)
    today = date.today()
    if df.empty:
        if selected > today: _future_quote(st, selected)
        else: st.info('No sales data available yet.')
        return

    if selected > today:
        _future_quote(st, selected)
        st.markdown('### 🗓 Preparation Snapshot')
        recent = df[df['Date'].dt.date <= today]
        last30 = recent[recent['Date'] >= pd.Timestamp(today - timedelta(days=30))]
        avg_daily = last30.groupby(last30['Date'].dt.date)['Amount'].sum().mean() if not last30.empty else 0
        avg_profit = last30.groupby(last30['Date'].dt.date)['Actual Profit'].sum().mean() if not last30.empty else 0
        c1,c2,c3 = st.columns(3)
        with c1: _card(st,'📊','30-Day Avg Sales',_money(avg_daily),'Average calendar day','#2563eb',True)
        with c2: _card(st,'📈','30-Day Avg Profit',_money(avg_profit),'Average calendar day','#15803d',True)
        with c3: _card(st,'🧾','Recent Bills',f"{recent['Bill No'].nunique():,}",'Historical bills available','#7c3aed',True)
        return

    chosen = df[df['Date'].dt.date == selected].copy()
    label = 'Today' if selected == today else selected.strftime('%d %b %Y')
    if chosen.empty:
        st.warning(f'No bills recorded for {label}.')
        recent = df[df['Date'].dt.date <= selected]
        if not recent.empty:
            st.markdown('### 📌 Historical Context')
            daily = recent.groupby(recent['Date'].dt.date)['Amount'].sum().tail(14)
            st.line_chart(daily, height=260)
        return

    sales_v = chosen['Amount'].sum(); bills = chosen['Bill No'].nunique(); qty = chosen['Qty'].sum(); profit = chosen['Actual Profit'].sum(); leakage = chosen['Profit Leakage'].sum(); avg = sales_v / bills if bills else 0
    st.caption(f'📍 Showing **{label}** • {bills:,} bills • {qty:,.0f} units')

    vals = [
        ('💰','Sales',_money(sales_v),'Billed sales','#2563eb'),
        ('🧾','Bills',f'{bills:,}','Unique bills','#7c3aed'),
        ('📦','Quantity',f'{qty:,.0f}','Units sold','#0891b2'),
        ('📈','Profit',_money(profit),'Actual profit','#15803d'),
        ('⚠️','Leakage',_money(leakage),'Potential leakage','#dc2626'),
        ('💳','Avg Bill',_money(avg),'Sales ÷ bills','#0369a1')]
    cols=st.columns(3,gap='medium')
    for i,item in enumerate(vals):
        with cols[i%3]: _card(st,*item)

    # Current target plans: one card per plan, never one card per CSO line.
    try:
        target_snapshot = get_current_target_snapshot(sales, load_products, load_cso, selected) if load_products and load_cso else pd.DataFrame()
    except Exception:
        target_snapshot = pd.DataFrame()
    # Prefer the target-aware loaders supplied by billing when available. The fallback above
    # intentionally keeps Home safe if a deployment has no CSO master yet.
    if not target_snapshot.empty:
        st.markdown('### 🎯 Current Target Progress')
        st.caption('Active target plans for the selected date. Each plan remains one target even when it covers multiple CSOs.')
        target_cols = st.columns(min(3, len(target_snapshot)))
        for i, r in target_snapshot.iterrows():
            with target_cols[i % len(target_cols)]:
                pct=float(r['Progress %'])
                st.html(f'''<div style="padding:16px 18px;border-radius:18px;background:linear-gradient(145deg,#ffffff,#f4f7fb);border:1px solid #dbe3f0;box-shadow:0 9px 20px rgba(15,23,42,.09);margin-bottom:12px"><div style="font-weight:900;color:#0f172a;font-size:15px">🎯 {r['Target Name']}</div><div style="font-size:11px;color:#64748b;margin-top:4px">{r['Metric']} · {int(r['CSOs'])} CSO(s)</div><div style="font-size:23px;font-weight:900;color:#2563eb;margin-top:10px">{pct:.1f}%</div><div style="height:9px;background:#e5e7eb;border-radius:99px;margin-top:8px;overflow:hidden"><div style="height:100%;width:{min(100,pct):.1f}%;background:linear-gradient(90deg,#2563eb,#7c3aed);border-radius:99px"></div></div><div style="font-size:11px;color:#64748b;margin-top:8px">Achieved <b style="color:#0f172a">{_fmt(r['Achieved'],r['Unit'])}</b> · Remaining <b style="color:#0f172a">{_fmt(r['Remaining'],r['Unit'])}</b></div></div>''')

    # Explicitly defined business-health indicators instead of unexplained gauges.
    st.markdown('### 🎛 Business Health')
    st.caption('Each indicator compares today with a clear baseline so the number has a business meaning.')
    prior30 = df[(df['Date'].dt.date < selected) & (df['Date'] >= pd.Timestamp(selected - timedelta(days=30)))]
    daily_sales = prior30.groupby(prior30['Date'].dt.date)['Amount'].sum() if not prior30.empty else pd.Series(dtype=float)
    sales_baseline = float(daily_sales.mean()) if not daily_sales.empty else sales_v
    margin = (profit / sales_v * 100) if sales_v else 0
    leakage_rate = (leakage / sales_v * 100) if sales_v else 0
    health = load_health_settings()
    sales_target_pct = float(health.get('Sales Pace Target', 100) or 100)
    margin_target = float(health.get('Profit Margin Target', 10) or 10)
    leakage_limit = float(health.get('Leakage Rate Limit', 3) or 3)
    avg_bill_target = float(health.get('Avg Bill Target', 0) or 0)
    bills_target = float(health.get('Bills Target', 0) or 0)
    qty_target = float(health.get('Quantity Target', 0) or 0)
    sales_target = max(sales_baseline * sales_target_pct / 100.0, 1)
    g1,g2,g3 = st.columns(3)
    with g1: _gauge(st,f'Sales Pace vs {sales_target_pct:.0f}% of 30-Day Avg',sales_v,sales_target,'higher','#2563eb','')
    with g2: _gauge(st,f'Profit Margin vs {margin_target:g}% Target',margin,margin_target,'higher','#15803d','%')
    with g3: _gauge(st,f'Leakage Rate vs {leakage_limit:g}% Limit',leakage_rate,leakage_limit,'lower','#dc2626','%')
    optional = []
    if avg_bill_target > 0: optional.append(('Average Bill', avg, avg_bill_target, 'higher', '#7c3aed', '₹'))
    if bills_target > 0: optional.append(('Bills', bills, bills_target, 'higher', '#0891b2', ''))
    if qty_target > 0: optional.append(('Quantity', qty, qty_target, 'higher', '#0369a1', ''))
    if optional:
        st.markdown('#### Additional Health Targets')
        hcols = st.columns(min(3, len(optional)))
        for i, item in enumerate(optional):
            with hcols[i % len(hcols)]: _gauge(st, f'{item[0]} vs Target', item[1], item[2], item[3], item[4], item[5])

    st.markdown('### 📊 Business Pulse')
    c1,c2 = st.columns([1.35,1])
    with c1:
        daily = df[df['Date'].dt.date <= selected].groupby(df[df['Date'].dt.date <= selected]['Date'].dt.date)['Amount'].sum().tail(21)
        st.markdown('#### Sales — Last 21 Days')
        st.line_chart(daily, height=280)
    with c2:
        top = chosen.groupby('CSO')['Amount'].sum().sort_values(ascending=False).head(7).rename('Sales').reset_index()
        st.markdown('#### 🏆 Top CSOs')
        if top.empty: st.info('No CSO activity.')
        else: st.bar_chart(top.set_index('CSO'), height=240)

    c3,c4 = st.columns(2)
    with c3:
        prod = chosen.groupby('Product')['Amount'].sum().sort_values(ascending=False).head(8).rename('Sales').reset_index()
        st.markdown('#### 🥇 Top Products')
        if not prod.empty: st.bar_chart(prod.set_index('Product'), height=250)
    with c4:
        cat = chosen.groupby('Category')['Amount'].sum().sort_values(ascending=False).head(8)
        cat_total = cat.sum()
        cat_tbl = pd.DataFrame({'Category':cat.index, 'Sales':cat.values})
        cat_tbl['Share %'] = (cat_tbl['Sales'] / cat_total * 100).round(1) if cat_total else 0
        st.markdown('#### 🏷 Category Mix — Sales Share')
        if not cat_tbl.empty:
            st.bar_chart(cat_tbl.set_index('Category')['Share %'], height=190)
            st.dataframe(cat_tbl.style.format({'Sales':'₹ {:,.0f}','Share %':'{:.1f}%'}), use_container_width=True, hide_index=True)

    st.markdown('### 🚨 Attention')
    w1,w2 = st.columns(2)
    with w1:
        # Watchlist means actual bills requiring attention, not products.
        leaks = _bill_summary(chosen, selected=selected, limit=8)
        leaks = leaks[leaks['Leakage'] > 0].copy()
        st.markdown('#### ⚠️ Bills With Profit Leakage')
        if leaks.empty:
            st.success('No leakage bills for this date. Excellent.')
        else:
            st.dataframe(leaks[['Bill No','Date','CSO','Amount','Leakage']].style.format({'Amount':'₹ {:,.0f}','Leakage':'₹ {:,.0f}'}), use_container_width=True, hide_index=True)
    with w2:
        st.markdown('#### 🧾 Latest Bills')
        recent = _bill_summary(df, selected=selected, limit=8)
        if recent.empty: st.info('No bills available.')
        else:
            st.dataframe(recent[['Bill No','Date','CSO','Amount','Qty']].style.format({'Amount':'₹ {:,.0f}','Qty':'{:,.0f}'}), use_container_width=True, hide_index=True)

    st.markdown('### 🧾 Recent Bills')
    summary = _bill_summary(df, selected=selected, limit=12)
    if summary.empty:
        st.info('No recent bills available.')
    else:
        st.dataframe(summary[['Bill No','Date','CSO','Amount','Qty','Leakage']].style.format({'Amount':'₹ {:,.0f}','Qty':'{:,.0f}','Leakage':'₹ {:,.0f}'}), use_container_width=True, hide_index=True)
        bill_choices = summary['Bill No'].tolist()
        if bill_choices:
            chosen_bill = st.selectbox('Open a recent bill', bill_choices, key='home_recent_bill')
            if st.button('✏️ Open Selected Bill', key='home_open_bill', type='primary'):
                st.session_state['open_bill_from_home'] = chosen_bill
                st.session_state['home_open_editor'] = True
                st.rerun()
