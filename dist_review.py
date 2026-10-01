# -*- coding: utf-8 -*-
"""dist_review.py — dist/BOM_New_Sheets_Review.csv: every service that got a BOM from the S'Rene / HCN
sheets or from a buffet menu, with its BOM cost next to what its single-service JOs ACTUALLY drew.
Revones repeats a service line per accounting entry, so lines are de-duplicated per JO x ServiceID
before sessions are counted (without that, sessions/JO reads 2.00 everywhere and every ratio doubles)."""
import json, pandas as pd
from jo_io import read_jo
from build_margin_data import read_parquet_safe

def build(margin_json, parquet, jo_x, out):
    S = json.load(open(margin_json, encoding='utf-8'))['services']
    new = [s for s in S if (s.get('revenue') or 0) > 0 and s.get('act_material_cost')
           and (s.get('bom_menu_src') or (s.get('bom_sheet') and 'SLC' not in s['bom_sheet']))]
    ids = {s['service_id'] for s in new}
    r = read_parquet_safe(parquet, columns=['Joborderno','ServiceID','ServedSessionConvert','Status'])
    r['sess'] = pd.to_numeric(r['ServedSessionConvert'], errors='coerce')
    r = r[(r['Status'] != 'Void') & (r['sess'] > 0)].drop_duplicates(['Joborderno','ServiceID'])
    one = r.groupby('Joborderno')['ServiceID'].nunique()
    rs = r[r['ServiceID'].isin(ids) & r['Joborderno'].isin(set(one[one == 1].index))]
    jo = read_jo(jo_x); jo['v'] = pd.to_numeric(jo['Total Value'], errors='coerce').abs()
    jov = jo.groupby('Job Order No')['v'].sum()
    rows = []
    for s in new:
        g = rs[rs['ServiceID'] == s['service_id']]
        m = jov.reindex(g['Joborderno'].unique()).dropna() if len(g) else []
        per = spj = None
        if len(m) >= 3:
            spj = g['sess'].sum() / g['Joborderno'].nunique()
            per = m.mean() / spj
        ms = s.get('bom_menu_src') or {}
        rows.append(dict(service_id=s['service_id'], service_name=s['service_name'],
            source=('เมนูบุฟเฟต์ ' + ms['src'] + ':' + ms['menu']) if ms else ('ชีต ' + (s.get('bom_sheet') or '')),
            revenue=round(s['revenue']), price=round(s.get('price') or 0, 2),
            bom_cost=s['act_material_cost'], cost_tier=s.get('cost_tier'), data_flag=s.get('data_flag'),
            cm_pct=None if s.get('b_cm_pct') is None else round(s['b_cm_pct'] * 100, 1),
            jo_drawn_per_unit=None if per is None else round(per, 2),
            sessions_per_jo=None if spj is None else round(spj, 2),
            diff_pct=None if not per else round((s['act_material_cost'] - per) / per * 100),
            n_jo_checked=len(m)))
    df = pd.DataFrame(rows).sort_values('revenue', ascending=False)
    df.to_csv(out, index=False, encoding='utf-8-sig')
    print(f"  {out}: {len(df)} บริการ (เทียบ JO ได้ {df.jo_drawn_per_unit.notna().sum()})")
    return df

if __name__ == '__main__':
    build('public/margin_data.json', '/mnt/user-data/uploads/data/Jo_Master_data.parquet',
          '/mnt/user-data/uploads/BOM_COGS/3_JO_Inventory_Detail_JO ปี 2026.xlsx',
          'dist/BOM_New_Sheets_Review.csv')
