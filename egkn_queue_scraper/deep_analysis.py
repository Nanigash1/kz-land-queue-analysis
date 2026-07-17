import pandas as pd
import numpy as np

OUT = "C:/Work_AK/projects/zher/egkn_queue_scraper/deep_analysis_output.md"
out_lines = []

def w(s=""):
    out_lines.append(str(s))

pd.set_option('display.max_columns', None)
pd.set_option('display.width', 300)

# ---------------------------------------------------------------
# Load egkn queue data
# ---------------------------------------------------------------
xl = pd.ExcelFile('C:/Work_AK/projects/zher/egkn_queue_scraper/egkn_queue_report.xlsx')
df_all = xl.parse(xl.sheet_names[0])  # "Все уровни"

cols = df_all.columns.tolist()
# Positional mapping (confirmed order)
COL_LVL = ['lvl1','lvl2','lvl3','lvl4','lvl5','lvl6']
rename_map = {
    cols[0]: 'lvl1', cols[1]: 'lvl2', cols[2]: 'lvl3', cols[3]: 'lvl4', cols[4]: 'lvl5', cols[5]: 'lvl6',
    cols[6]: 'node_name', cols[7]: 'level_num', cols[8]: 'kato', cols[9]: 'kato_parent',
    cols[10]: 'is_leaf', cols[11]: 'wait_here', cols[12]: 'wait_cum',
    cols[13]: 'issued_here', cols[14]: 'issued_cum', cols[15]: 'pct_issued'
}
df_all = df_all.rename(columns=rename_map)

for c in ['wait_here','wait_cum','issued_here','issued_cum','pct_issued','level_num']:
    df_all[c] = pd.to_numeric(df_all[c], errors='coerce')

w(f"# Deep Analysis Output\n")
w(f"Total rows in 'Все уровни': {len(df_all)}")
w(f"Level counts:\n{df_all['level_num'].value_counts().sort_index().to_string()}\n")

# ============================================================
# A) Top-15 oblasts (level 1) by ascending / descending wait_cum
# ============================================================
regions = df_all[df_all['level_num'] == 1].copy()
regions = regions[['lvl1','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].rename(columns={'lvl1':'region'})
regions = regions.sort_values('wait_cum')

w("\n## A) Regions (Level 1) — queue size ranking\n")
w("### A1) Top-15 SHORTEST cumulative queue (ascending wait_cum)\n")
w(regions.sort_values('wait_cum').head(15).to_markdown(index=False))
w("\n### A2) Top-15 LONGEST cumulative queue (descending wait_cum)\n")
w(regions.sort_values('wait_cum', ascending=False).head(15).to_markdown(index=False))
w("\n### A3) Full region table (all, sorted ascending by wait_cum)\n")
w(regions.to_markdown(index=False))

# ============================================================
# B) Top-30 settlements nationwide with shortest MEANINGFUL queue
#    filter: is_leaf == 'Да', wait_here small, issued_cum >= 1
# ============================================================
leaf = df_all[df_all['is_leaf'].astype(str).str.strip() == df_all['is_leaf'].astype(str).str.strip()]
# determine actual "leaf yes" value
leaf_vals = df_all['is_leaf'].dropna().unique().tolist()
w(f"\n\nDEBUG leaf values: {leaf_vals}")

df_leaf = df_all[df_all['is_leaf'].astype(str).str.contains('Да', na=False)].copy()
w(f"DEBUG leaf rows count: {len(df_leaf)}")

# Meaningful filter: wait_here between 1 and 10 (small but nonzero queue movement expected),
# and issued_cum >= 1 (system has actually issued land there -> proven functioning point)
w("\n## B) Top settlements nationwide with short but MEANINGFUL queue\n")
w("Filter rationale: is_leaf='Да' (actual settlement, no children), wait_here <= 10 (short wait), issued_cum >= 1 (at least 1 plot already issued historically -> point is active, not simply empty/unused). This avoids meaningless 0-wait/0-issued dead points.")

filt_b = df_leaf[(df_leaf['wait_here'] >= 1) & (df_leaf['wait_here'] <= 10) & (df_leaf['issued_cum'] >= 1)].copy()
filt_b = filt_b.sort_values(['wait_here','issued_cum'], ascending=[True, False])
w(f"\nRows matching filter (1<=wait_here<=10, issued_cum>=1): {len(filt_b)}")
disp_b = filt_b[['lvl1','lvl2','lvl3','lvl4','node_name','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].head(30)
w(disp_b.to_markdown(index=False))

# also show wait_here==0 but issued_cum>=1 as alt view (already served, currently zero queue)
filt_b0 = df_leaf[(df_leaf['wait_here'] == 0) & (df_leaf['issued_cum'] >= 1)].copy()
w(f"\n### B-alt) Settlements with wait_here==0 AND issued_cum>=1 (queue currently fully cleared, count={len(filt_b0)})")
w(filt_b0[['lvl1','lvl2','lvl3','lvl4','node_name','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].sort_values('issued_cum', ascending=False).head(30).to_markdown(index=False))

# ============================================================
# C) Almaty oblast deep dive
# ============================================================
w("\n\n## C) Almaty oblast (Алматинская) deep dive\n")
alm_mask = df_all['lvl1'].astype(str).str.contains('Алматинск', na=False)
df_alm = df_all[alm_mask].copy()
w(f"Total rows under Almaty oblast (all levels): {len(df_alm)}")
w(f"Level breakdown:\n{df_alm['level_num'].value_counts().sort_index().to_string()}")

# C1 districts (level 2)
districts = df_alm[df_alm['level_num'] == 2][['lvl2','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].rename(columns={'lvl2':'district'})
districts = districts.sort_values('wait_cum')
w("\n### C1) Districts of Almaty oblast (Level 2), sorted by ascending cumulative queue\n")
w(districts.to_markdown(index=False))

shortest_districts = districts.head(5)['district'].tolist()
longest_districts = districts.tail(5)['district'].tolist()
w(f"\nShortest-queue districts: {shortest_districts}")
w(f"Longest-queue districts: {longest_districts}")

# C2 detail level3 for shortest & longest districts
w("\n### C2) Level-3 (округа/города) detail for the 5 SHORTEST-queue districts\n")
for d in shortest_districts:
    sub = df_alm[(df_alm['lvl2'] == d) & (df_alm['level_num'] == 3)][['lvl3','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].rename(columns={'lvl3':'okrug'})
    sub = sub.sort_values('wait_cum')
    w(f"\n**District: {d}**  (n_okrugs={len(sub)})\n")
    w(sub.to_markdown(index=False))

w("\n### C3) Level-3 (округа/города) detail for the 5 LONGEST-queue districts\n")
for d in longest_districts:
    sub = df_alm[(df_alm['lvl2'] == d) & (df_alm['level_num'] == 3)][['lvl3','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].rename(columns={'lvl3':'okrug'})
    sub = sub.sort_values('wait_cum')
    w(f"\n**District: {d}**  (n_okrugs={len(sub)})\n")
    w(sub.to_markdown(index=False))

# C4 top-20 leaf settlements in Almaty oblast with short meaningful queue
df_alm_leaf = df_alm[df_alm['is_leaf'].astype(str).str.contains('Да', na=False)].copy()
w(f"\n### C4) Top-20 settlements (leaf nodes) in Almaty oblast, shortest meaningful queue")
w("Same filter as section B: wait_here between 1 and 10, issued_cum >= 1.")
filt_c4 = df_alm_leaf[(df_alm_leaf['wait_here'] >= 1) & (df_alm_leaf['wait_here'] <= 10) & (df_alm_leaf['issued_cum'] >= 1)].copy()
filt_c4 = filt_c4.sort_values(['wait_here','issued_cum'], ascending=[True, False])
w(f"Rows matching filter: {len(filt_c4)}")
disp_c4 = filt_c4[['lvl2','lvl3','lvl4','node_name','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].head(20)
w(disp_c4.to_markdown(index=False))

if len(filt_c4) < 20:
    w(f"\n(Only {len(filt_c4)} matched the strict filter (wait_here 1-10). Almaty oblast settlements tend to have larger absolute wait_here values than the rest of the country. Showing top-20 leaf settlements in Almaty oblast with issued_cum>=1, ranked by ASCENDING wait_here instead, as the best available 'meaningful + short queue' proxy.)")
    filt_c4c = df_alm_leaf[df_alm_leaf['issued_cum'] >= 1].copy().sort_values(['wait_here','issued_cum'], ascending=[True, False])
    w(filt_c4c[['lvl2','lvl3','lvl4','node_name','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].head(20).to_markdown(index=False))

# ============================================================
# D) Compare with sauda auction lots by region
# ============================================================
w("\n\n## D) Comparison with auction lots (sauda_land_report.xlsx)\n")
xl2 = pd.ExcelFile('C:/Work_AK/projects/zher/sauda_land_auctions_scraper/sauda_land_report.xlsx')
w(f"Sauda sheets: {xl2.sheet_names}")
df_lots = xl2.parse(xl2.sheet_names[0])
lot_cols = df_lots.columns.tolist()
w(f"Lot columns: {lot_cols}")
lot_rename = {
    lot_cols[0]: 'lot_number', lot_cols[1]: 'lot_title', lot_cols[2]: 'auction_datetime',
    lot_cols[3]: 'region', lot_cols[4]: 'price_text', lot_cols[5]: 'status',
    lot_cols[6]: 'link', lot_cols[7]: 'price_kzt'
}
df_lots = df_lots.rename(columns=lot_rename)
df_lots['price_kzt'] = pd.to_numeric(df_lots['price_kzt'], errors='coerce')

df_summary = xl2.parse(xl2.sheet_names[1])
sum_cols = df_summary.columns.tolist()
w(f"Summary columns: {sum_cols}")
df_summary = df_summary.rename(columns={sum_cols[0]: 'region', sum_cols[1]: 'lot_count'})

# compute price stats per region directly from lots too
price_stats = df_lots.groupby('region')['price_kzt'].agg(['count','median','mean']).reset_index()
price_stats.columns = ['region','n_lots_priced','median_price_kzt','mean_price_kzt']

merged = df_summary.merge(price_stats, on='region', how='left')

def norm_region(s):
    if pd.isna(s):
        return s
    s = str(s)
    s = s.replace('обл.', '').replace('Область', '').replace('область', '')
    s = s.replace('г.', '').strip()
    return s.strip().lower()

merged['region_norm'] = merged['region'].apply(norm_region)
regions_j = regions.copy()
regions_j['region_norm'] = regions_j['region'].apply(norm_region)

w(f"\nUnique regions in auction summary ({len(df_summary)}): {df_summary['region'].tolist()}")
w(f"\nUnique regions in egkn Level-1 ({len(regions)}): {regions['region'].tolist()}")

merged_full = merged.merge(regions_j, on='region_norm', how='outer', suffixes=('_auction','_egkn'), indicator=True)
w("\n### D0) Region name join diagnostic (merge indicator, after normalizing 'обл./область/г.' prefixes-suffixes)\n")
w(merged_full[['region_auction','region_egkn','_merge']].to_markdown(index=False))

w("\n### D1) Region-level comparison table: queue (cumulative) vs auction lots vs price\n")
final_d = merged_full.drop(columns=['_merge','region_norm'])
final_d['region'] = final_d['region_egkn'].fillna(final_d['region_auction'])
final_d = final_d[['region','wait_here','wait_cum','issued_here','issued_cum','pct_issued','lot_count','n_lots_priced','median_price_kzt','mean_price_kzt']]
final_d = final_d.sort_values('wait_cum', na_position='last')
w(final_d.to_markdown(index=False))

# correlation
valid = final_d.dropna(subset=['wait_cum','lot_count'])
if len(valid) >= 3:
    corr = valid['wait_cum'].corr(valid['lot_count'])
    w(f"\nPearson correlation (region cumulative queue vs auction lot count), n={len(valid)}: r = {corr:.3f}")
    corr_s = valid['wait_cum'].corr(valid['lot_count'], method='spearman')
    w(f"Spearman correlation: rho = {corr_s:.3f}")

# ============================================================
# E) Other interesting observations
# ============================================================
w("\n\n## E) Other statistical observations\n")

# E1: pct_issued distribution overall (regions level1)
w("### E1) % issued distribution across all Level-1 regions\n")
w(regions['pct_issued'].describe().to_frame().to_markdown())

# E2: Zero-queue-ever regions/settlements (leaf, wait_cum==0 and issued_cum==0) - dead points
dead = df_leaf[(df_leaf['wait_cum'] == 0) & (df_leaf['issued_cum'] == 0)]
w(f"\n### E2) 'Dead' leaf settlements (wait_cum==0 AND issued_cum==0, i.e. system shows zero activity ever): {len(dead)} out of {len(df_leaf)} leaf nodes ({100*len(dead)/len(df_leaf):.1f}%)")

# E3: settlements with huge wait_here queue (top 15 nationwide, worst)
w("\n### E3) Top-15 leaf settlements NATIONWIDE with LONGEST queue (wait_here)\n")
worst = df_leaf.sort_values('wait_here', ascending=False)[['lvl1','lvl2','lvl3','lvl4','node_name','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].head(15)
w(worst.to_markdown(index=False))

# E4: highest pct_issued leaf settlements with meaningful volume (issued_cum>=50)
w("\n### E4) Leaf settlements with issued_cum>=50 and HIGHEST pct_issued (most 'efficiently cleared' active points)\n")
eff = df_leaf[df_leaf['issued_cum'] >= 50].sort_values('pct_issued', ascending=False)[['lvl1','lvl2','lvl3','lvl4','node_name','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].head(15)
w(eff.to_markdown(index=False))

# E5: lowest pct_issued leaf settlements with meaningful volume (wait_cum>=50) - worst backlog
w("\n### E5) Leaf settlements with wait_cum>=50 and LOWEST pct_issued (biggest backlog relative to output)\n")
backlog = df_leaf[df_leaf['wait_cum'] >= 50].sort_values('pct_issued', ascending=True)[['lvl1','lvl2','lvl3','lvl4','node_name','wait_here','wait_cum','issued_here','issued_cum','pct_issued']].head(15)
w(backlog.to_markdown(index=False))

# E6: national totals
total_wait = regions['wait_cum'].sum()
total_issued = regions['issued_cum'].sum()
w(f"\n### E6) National totals (sum across Level-1 regions)\n")
w(f"Total waiting (cumulative): {total_wait:,.0f}")
w(f"Total issued (cumulative, all history): {total_issued:,.0f}")
w(f"National % issued of (issued+waiting): {100*total_issued/(total_issued+total_wait):.2f}%")

# E7: auction price stats overall + status breakdown
w(f"\n### E7) Auction lots overview\n")
w(f"Total lots: {len(df_lots)}")
w(df_lots['status'].value_counts().to_frame().to_markdown())
w(f"\nPrice (KZT) describe:\n")
w(df_lots['price_kzt'].describe().to_frame().to_markdown())

# E8 top 10 most expensive lots
w("\n### E8) Top-10 most expensive auction lots\n")
w(df_lots.sort_values('price_kzt', ascending=False)[['lot_number','lot_title','region','price_kzt','status']].head(10).to_markdown(index=False))

# E9 level distribution sanity check + duplicate kato check
w(f"\n### E9) Sanity checks\n")
w(f"Duplicate KATO codes: {df_all['kato'].duplicated().sum()}")
w(f"Rows with wait_cum < wait_here (should be impossible, sanity check): {(df_all['wait_cum'] < df_all['wait_here']).sum()}")
w(f"Rows with issued_cum < issued_here (should be impossible): {(df_all['issued_cum'] < df_all['issued_here']).sum()}")

with open(OUT, 'w', encoding='utf-8') as f:
    f.write("\n".join(out_lines))

print("DONE, wrote", OUT, "lines:", len(out_lines))
