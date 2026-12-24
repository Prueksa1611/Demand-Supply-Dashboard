"""Usage: python export.py "Demand and Supply Planning.xlsm" data.json
Writes summarised data only (no VIN numbers). Needs: pip install pandas openpyxl
Layout of the 21 Dec 2026 workbook (sheets: Confirmed Shipment, Vin List, Summary shipment ...). Columns are read by header name."""
import sys, json, pandas as pd

src, out = sys.argv[1], sys.argv[2]
x = pd.ExcelFile(src)
def ser(v):  # Excel stores some dates as serial numbers
    return pd.Timestamp('1899-12-30') + pd.Timedelta(days=float(v)) if isinstance(v, (int, float)) and not pd.isna(v) else v
iso = lambda d: None if pd.isna(ser(d)) else pd.Timestamp(ser(d)).strftime('%Y-%m-%d')
key = lambda m, c: f"{str(m).strip()}|{'' if pd.isna(c) else str(c).strip()}".lower()
dt = lambda s: pd.to_datetime(s.map(ser), errors='coerce')

# Calculated: counts that do not depend on today (D rev, E dealer, G booking, I confirmed order, J placed PO); row 3 holds source dates
top = x.parse('Calculated', header=None, nrows=3)
cal = x.parse('Calculated', header=None, skiprows=3).iloc[:, [0, 1, 2, 3, 4, 6, 8, 9]]
cal = cal[cal[0].isin(['CBU', 'CKD']) & ~cal[2].isin(['SUB-TTL', 'TOTAL', 'Grand Total'])]
calc = [[r[0], r[1], r[2]] + [0 if pd.isna(v) else int(v) for v in r[3:]] for r in cal.itertuples(index=False)]

# Confirmed Shipment -> daily series (key = Model | Color Mapped, same as the Calculated formulas)
sh = x.parse('Confirmed Shipment')
sh = sh.rename(columns={'Ordering Period': 'per', 'Column2': 'year', 'Year': 'year', 'Model': 'model', 'Color Mapped': 'color', 'ETA': 'eta', 'Qty.': 'qty'})
sh['eta'] = dt(sh['eta'])
g = sh.dropna(subset=['eta']).groupby(['model', 'color', 'per', 'year', 'eta'], dropna=False)['qty'].sum().reset_index()
ship = [[key(r.model, r.color), r.per, r.year, iso(r.eta), int(r.qty)] for r in g.itertuples()]

# Vin List -> counts by ETA / tax date; pending tax by model (Tax Payment Date = Pending)
v = x.parse('Vin List').rename(columns={'Model Mapped': 'model', 'Color Mapped': 'color', 'Ordering Period': 'per', 'ETA': 'eta', 'Tax Payment Date': 'tax'})
v = v.drop(columns=['Year'], errors='ignore'); v['year'] = v['per'].astype(str).str[:5]
bk0 = x.parse('RawData Booking')
bdate = pd.Timestamp(ser(top.iloc[2, 6]))                      # Calculated G3 = booking date
cut = bdate - pd.Timedelta(days=14)
y = v[v['year'].eq('Y2026')].copy(); y['td'] = dt(y['tax'])
y = y[y['tax'].astype(str).eq('Pending') | (y['td'] >= cut)]
y['t'] = ['Pending' if str(a) == 'Pending' else iso(b) for a, b in zip(y['tax'], y['td'])]
y['color'] = y['color'].fillna('').astype(str).str.strip()
taxd = [[m, c, t, int(len(p))] for (m, c, t), p in y.groupby(['model', 'color', 't'])]
v['eta'], v['tax'] = dt(v['eta']), dt(v['tax'])
v['k'] = [key(m, c) for m, c in zip(v.model, v.color)]
g = v.groupby(['k', 'per', 'year', 'eta', 'tax'], dropna=False).size().reset_index(name='n')
vin = [[r.k, r.per, r.year, iso(r.eta), iso(r.tax), int(r.n)] for r in g.itertuples()]

# Summary shipment: org, model, color, type, production date, ETA, Qty., Total PO, grid date
s = x.parse('Summary shipment', usecols='A:I')
s.columns = ['org', 'model', 'color', 'type', 'prod', 'eta', 'qty', 'tpo', 'grid']
s = s[s['model'].notna() & s['qty'].notna()]
s['tpo'] = pd.to_numeric(s['tpo'], errors='coerce').fillna(0)
s['grid'] = dt(s['grid']); s['eta'] = dt(s['eta'])
ss = [[r.org, key(r.model, r.color), r.type, iso(r.grid), int(r.qty), r.model, r.color, iso(r.eta), int(r.tpo)] for r in s.itertuples()]

# Sales Contract -> Open LC rows (model, color, qty, CRM PO, period, status, Open LC70%/DLC100% date)
sc = x.parse('Sales Contract')
sc = sc[sc['Open LC70%/DLC 100%'].notna()]
lc = [[r['Model'], r['Color'], int(r['Qty.']), r['CRM PO no.'], r['Ordering Period'], r['Status (Remark)'] if isinstance(r['Status (Remark)'], str) else '', iso(r['Open LC70%/DLC 100%'])]
      for _, r in sc.iterrows()]

# Source dates (Calculated row 3)
d3r = lambda i: iso(top.iloc[2, i])
meta = {'dealer': d3r(4), 'booking': d3r(6), 'byd': iso(s[s['type'].eq('BYD Stock')]['eta'].max())}
bkraw = {'total': int(len(bk0)), 'coded': int(bk0['Model Mapped'].notna().sum()), 'nomodel': int(bk0['Model Mapped'].isna().sum())}
hd = {k: d3r(c) for k, c in dict(p3=15, q3=16, r3=17, s3=18, t3=20, u3=21, x3=24).items()}
d3 = {k: d3r(i) for k, i in dict(P=15, Q=16, R=17, T=21, W=24, X=25, Y=26).items()}  # P received-from, Q/R month of confirmed/plan, T=Dec production, W/X/Y=Jan/Feb/Mar production
grid = [c for c in top.iloc[2, 27:61].tolist() if not pd.isna(c) and hasattr(c, 'year')]
d3['G0'], d3['G1'] = iso(grid[0]), iso(grid[-1])
d3['BN'] = iso(s['grid'].max())
data = {'meta': meta, 'd3': d3, 'hd': hd, 'bkraw': bkraw, 'q3': d3['Q'], 'r3': d3['R'], 'maxEta': iso(sh['eta'].max()),
        'calc': calc, 'ship': ship, 'vin': vin, 'ss': ss, 'lc': lc, 'taxd': taxd}
def clean(o):
    if isinstance(o, float) and o != o: return None
    if isinstance(o, list): return [clean(i) for i in o]
    if isinstance(o, dict): return {k: clean(i) for k, i in o.items()}
    return o
json.dump(clean(data), open(out, 'w'), separators=(',', ':'), default=str, allow_nan=False)
print(meta, d3, {k: len(v) for k, v in data.items() if isinstance(v, list)})
