"""VBA makrosunun üretmesi gereken rakamları pandas ile bağımsız olarak hesaplar (doğrulama için)."""
import json, sys
import pandas as pd

# Kullanım: python dogrulama.py online_retail_II.xlsx
SRC = sys.argv[1] if len(sys.argv) > 1 else 'online_retail_II.xlsx'
d = pd.read_excel(SRC, sheet_name='Year 2010-2011', dtype={'Invoice': str, 'StockCode': str, 'Description': str})
d['InvoiceDate'] = pd.to_datetime(d.InvoiceDate)
d = d.copy()
SERVICE = {'POST', 'DOT', 'M', 'C2', 'D', 'S', 'AMAZONFEE', 'BANK CHARGES', 'CRUK', 'PADS', 'B'}
code = d.StockCode.str.upper().str.strip()
svc = code.isin(SERVICE) | code.str.startswith('ADJUST') | code.str.startswith('TEST')
inv = d.Invoice.str.upper()
isC, isA = inv.str.startswith('C'), inv.str.startswith('A')
sale = ~isC & ~isA & (d.Quantity > 0) & (d.Price > 0) & ~svc
ret = isC & ~svc
d['amt'] = d.Quantity * d.Price
d['mk'] = d.InvoiceDate.dt.year * 100 + d.InvoiceDate.dt.month
out = {'rows': int(len(d)), 'sale_rows': int(sale.sum()), 'return_rows': int(ret.sum()),
       'excluded': {'hizmet_kodu': int(svc.sum()), 'A_fatura': int((isA & ~svc).sum()),
                    'diger': int((~sale & ~ret & ~svc & ~isA).sum())}, 'months': {}}
S, R = d[sale], d[ret]
for mk in sorted(d.mk.unique()):
    s, r = S[S.mk == mk], R[R.mk == mk]
    brut = s.amt.sum(); iade = -r.amt.sum()
    days = s.groupby(s.InvoiceDate.dt.day).amt.sum() - r.groupby(r.InvoiceDate.dt.day).amt.sum().reindex(s.InvoiceDate.dt.day.unique(), fill_value=0)
    prod = s.groupby(s.StockCode.str.upper().str.strip()).amt.sum().sort_values(ascending=False).head(10)
    ctry = s.groupby('Country').amt.sum().sort_values(ascending=False).head(10)
    out['months'][str(mk)] = {
        'brut': round(brut, 2), 'iade': round(iade, 2), 'net': round(brut - iade, 2),
        'siparis': int(s.Invoice.nunique()), 'musteri': int(s['Customer ID'].dropna().nunique()),
        'sepet': round(brut / s.Invoice.nunique(), 2), 'gun': int(s.InvoiceDate.dt.day.nunique()),
        'top_urun': [[k, round(v, 2)] for k, v in prod.items()],
        'top_ulke': [[k, round(v, 2)] for k, v in ctry.items()],
    }
json.dump(out, open('beklenen.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
print(json.dumps({k: v for k, v in out.items() if k != 'months'}, ensure_ascii=False))
for mk, m in out['months'].items():
    print(mk, m['brut'], m['iade'], m['net'], m['siparis'], m['musteri'], m['sepet'], m['top_ulke'][0])
