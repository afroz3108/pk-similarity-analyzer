import streamlit as st
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from io import BytesIO
import xlsxwriter

st.set_page_config(page_title="Profile Similarity Analyzer", layout="wide")
st.title("🧬 Profile Similarity Analyzer")
st.caption("Upload your PK data (Analyte, SubjectID, Time, Concentration) and get a full Excel report with graphs, proportionality factors, and cross-analyte comparison.")

corr_thresh = st.sidebar.slider("Correlation Threshold", 0.90, 0.999, 0.99, 0.001, format="%.3f")

uploaded_file = st.file_uploader("Upload Excel file", type=["xlsx", "xls"])

# ── Proportionality Factor ───────────────────────────────────
def calc_prop_factor(v1, v2):
    with np.errstate(divide='ignore', invalid='ignore'):
        p1_avg = np.nanmean(np.where(np.isfinite(v1**2),    v1**2,    np.nan))
        p2_avg = np.nanmean(np.where(np.isfinite(v1*v2),    v1*v2,    np.nan))
        if p1_avg == 0 or not np.isfinite(p1_avg):
            return np.nan
        return p2_avg / p1_avg

# ── Excel Styling helpers ────────────────────────────────────
def make_formats(workbook):
    return {
        'center' : workbook.add_format({'align':'center','valign':'vcenter','border':1}),
        'header' : workbook.add_format({'bold':True,'align':'center','valign':'vcenter',
                                        'border':1,'bg_color':'#DCE6F1'}),
        'title'  : workbook.add_format({'bold':True,'font_size':12}),
        'corr'   : workbook.add_format({'num_format':'0.000000','align':'center',
                                        'valign':'vcenter','border':1}),
        'factor' : workbook.add_format({'num_format':'0.0000','align':'center',
                                        'valign':'vcenter','border':1}),
        'pct'    : workbook.add_format({'num_format':'0.00','align':'center',
                                        'valign':'vcenter','border':1}),
    }

# ── Reusable: build one pair's graphs + table into a sheet ──
def write_pair_block(ws, row_cursor, col_offset,
                     s1, s2, corr, prop_factor, analyte,
                     v1, v2, times, fmt, serial_idx):
    """
    Writes 2 graphs side-by-side + table starting at
    (row_cursor, col_offset) in ws.
    Graph1 at col_offset, Graph2 at col_offset+9.
    Returns new row_cursor after this block.
    """
    v2_wf    = v2 / prop_factor
    v2_wf = np.round(v2_wf, 2)
    new_name = f"{s2}_with_factor"
    indices  = list(range(len(times)))

    # % difference — rounded to 2 decimal places
    meanAB = (v1 + v2) / 2
    with np.errstate(divide='ignore', invalid='ignore'):
        pct_diff = np.abs(v1 - v2) / meanAB * 100
        pct_diff[np.isnan(pct_diff)] = 0
        pct_diff = np.round(pct_diff, 2)

    # ── Graph 1: X = Time ───────────────────────────────────
    fig1, ax1 = plt.subplots(figsize=(6, 4))
    ax1.plot(times, v1,    marker='o', linestyle='-',  label=s1)
    ax1.plot(times, v2,    marker='*', linestyle='-',  label=s2)
    ax1.plot(times, v2_wf, marker='s', linestyle='--', label=new_name, color='green')
    ax1.set_xlabel("Time")
    ax1.set_ylabel("Concentration")
    ax1.set_title(f"[{analyte}] X=Time | {s1} vs {s2}\n"
                  f"Corr={corr:.6f} | PF={prop_factor:.4f}")
    ax1.legend(fontsize=7)
    plt.tight_layout()
    img1 = BytesIO()
    fig1.savefig(img1, format='png', dpi=150)
    plt.close(fig1)
    img1.seek(0)
    ws.insert_image(row_cursor, col_offset,
                    f"{analyte}_{s1}_vs_{s2}_time_{col_offset}.png",
                    {'image_data': img1})

    # ── Graph 2: X = Index ──────────────────────────────────
    fig2, ax2 = plt.subplots(figsize=(6, 4))
    ax2.plot(indices, v1,    marker='o', linestyle='-',  label=s1)
    ax2.plot(indices, v2,    marker='*', linestyle='-',  label=s2)
    ax2.plot(indices, v2_wf, marker='s', linestyle='--', label=new_name, color='green')
    ax2.set_xlabel("Timepoint Index")
    ax2.set_ylabel("Concentration")
    ax2.set_title(f"[{analyte}] X=Index | {s1} vs {s2}\n"
                  f"PF={prop_factor:.4f}")
    ax2.legend(fontsize=7)
    plt.tight_layout()
    img2 = BytesIO()
    fig2.savefig(img2, format='png', dpi=150)
    plt.close(fig2)
    img2.seek(0)
    ws.insert_image(row_cursor, col_offset + 9,
                    f"{analyte}_{s1}_vs_{s2}_index_{col_offset}.png",
                    {'image_data': img2})

    # ── Table ────────────────────────────────────────────────
    table_start = row_cursor + 20
    ws.merge_range(table_start, col_offset, table_start, col_offset + 5,
                   f"[{analyte}] {s1} vs {s2} | Corr={corr:.6f} | PF={prop_factor:.4f}",
                   fmt['title'])

    hrow = table_start + 1
    for ci, h in enumerate(["Sr.", "Timepoint", s1, s2, "% Diff", new_name]):
        ws.write(hrow, col_offset + ci, h, fmt['header'])

    for i, tp in enumerate(times):
        r = hrow + 1 + i
        ws.write(r, col_offset + 0, i + 1,              fmt['center'])
        ws.write(r, col_offset + 1, float(tp),           fmt['center'])
        ws.write(r, col_offset + 2, float(v1[i]),        fmt['center'])
        ws.write(r, col_offset + 3, float(v2[i]),        fmt['center'])
        ws.write(r, col_offset + 4, float(pct_diff[i]),  fmt['pct'])
        ws.write(r, col_offset + 5, float(v2_wf[i]),     fmt['center'])

    return hrow + 1 + len(times) + 3


def run_analysis(df, corr_thresh):
    df.columns = df.columns.str.strip()

    col_map = {c.lower().strip(): c for c in df.columns}
    rename = {}
    for src, dst in [('analyte','Analyte'), ('subject id','SubjectID'),
                     ('timepoint','Time'), ('concentration','Concentration')]:
        if src in col_map and col_map[src] != dst:
            rename[col_map[src]] = dst
    if rename:
        df.rename(columns=rename, inplace=True)

    df['Concentration'] = pd.to_numeric(df['Concentration'], errors='coerce')
    df['Time']          = pd.to_numeric(df['Time'],          errors='coerce')
    df.dropna(subset=['Analyte', 'SubjectID', 'Time', 'Concentration'], inplace=True)

    analytes = sorted(df['Analyte'].unique())

    status = st.empty()
    status.info(f"Data loaded: {len(df)} rows | {df['SubjectID'].nunique()} subjects | {len(analytes)} analyte(s): {analytes}")

    analyte_pairs  = {}
    analyte_pivots = {}
    analyte_mats   = {}

    for analyte in analytes:
        sub   = df[df['Analyte'] == analyte]
        pivot = sub.pivot_table(index='Time', columns='SubjectID',
                                values='Concentration', aggfunc='mean').sort_index()
        mat      = pivot.T.fillna(0)
        corr_mat = mat.T.corr()
        pairs    = []

        for i, s1 in enumerate(mat.index):
            for s2 in mat.index[i+1:]:
                r = corr_mat.loc[s1, s2]
                if r < corr_thresh:
                    continue
                v1 = mat.loc[s1].values
                v2 = mat.loc[s2].values
                pf = calc_prop_factor(v1, v2)
                pairs.append([s1, s2, r, pf])

        pairs.sort(key=lambda x: x[2], reverse=True)
        analyte_pairs[analyte]  = pairs
        analyte_pivots[analyte] = pivot
        analyte_mats[analyte]   = mat

    if len(analytes) > 1:
        pair_sets   = [set((r[0],r[1]) for r in analyte_pairs[a]) for a in analytes]
        common_keys = pair_sets[0]
        for s in pair_sets[1:]:
            common_keys &= s
    else:
        common_keys = set()

    output_buffer = BytesIO()
    workbook     = xlsxwriter.Workbook(output_buffer, {'in_memory': True})
    fmt          = make_formats(workbook)

    # SUMMARY SHEET
    ws_sum = workbook.add_worksheet("Summary")
    sum_headers = ["Serial No.", "Analyte", "Profile1", "Profile2",
                   "Correlation", "Proportionality Factor"]
    for ci, h in enumerate(sum_headers):
        ws_sum.write(0, ci, h, fmt['header'])

    srow = 1
    summary_rows_for_preview = []
    for analyte in analytes:
        for serial, (s1, s2, corr, pf) in enumerate(analyte_pairs[analyte], start=1):
            ws_sum.write(srow, 0, serial,  fmt['center'])
            ws_sum.write(srow, 1, analyte, fmt['center'])
            ws_sum.write(srow, 2, s1,      fmt['center'])
            ws_sum.write(srow, 3, s2,      fmt['center'])
            ws_sum.write(srow, 4, corr,    fmt['corr'])
            ws_sum.write(srow, 5, pf,      fmt['factor'])
            summary_rows_for_preview.append([serial, analyte, s1, s2, corr, pf])
            srow += 1

    # PER-ANALYTE GRAPH SHEETS
    progress = st.progress(0, text="Building graph sheets...")
    total_analytes = max(len(analytes), 1)
    for a_i, analyte in enumerate(analytes):
        pairs = analyte_pairs[analyte]
        if pairs:
            pivot = analyte_pivots[analyte]
            mat   = analyte_mats[analyte]
            times = pivot.index.values

            sheet_name = f"Graphs_{analyte}"[:31]
            ws_g = workbook.add_worksheet(sheet_name)

            row_cursor = 0
            for serial_idx, (s1, s2, corr, prop_factor) in enumerate(pairs, start=1):
                v1 = mat.loc[s1].values
                v2 = mat.loc[s2].values

                row_cursor = write_pair_block(
                    ws=ws_g, row_cursor=row_cursor, col_offset=0,
                    s1=s1, s2=s2, corr=corr, prop_factor=prop_factor,
                    analyte=analyte, v1=v1, v2=v2, times=times,
                    fmt=fmt, serial_idx=serial_idx
                )
        progress.progress((a_i + 1) / total_analytes, text=f"Built sheet for {analyte}")

    # COMPARE ALL ANALYTES SHEET
    if len(analytes) > 1:
        ws_cmp = workbook.add_worksheet("Compare_All_Analytes")

        if not common_keys:
            ws_cmp.write(0, 0, "No common pairs found across all analytes.", fmt['title'])
        else:
            lookup = {}
            for analyte in analytes:
                for s1, s2, corr, pf in analyte_pairs[analyte]:
                    lookup[(s1, s2, analyte)] = (corr, pf)

            def avg_corr(pk):
                s1, s2 = pk
                vals = [lookup.get((s1,s2,a),(0,0))[0] or 0 for a in analytes]
                return sum(vals)/len(vals)

            sorted_common = sorted(common_keys, key=avg_corr, reverse=True)

            cmp_headers = (["Serial No.", "Profile1", "Profile2"] +
                           [f"{a} — Correlation" for a in analytes] +
                           [f"{a} — Prop Factor" for a in analytes])
            for ci, h in enumerate(cmp_headers):
                ws_cmp.write(0, ci, h, fmt['header'])

            for ridx, (s1, s2) in enumerate(sorted_common, start=1):
                corrs = [lookup.get((s1,s2,a),(None,None))[0] for a in analytes]
                pfs   = [lookup.get((s1,s2,a),(None,None))[1] for a in analytes]
                row_vals = [ridx, s1, s2] + corrs + pfs
                for ci, v in enumerate(row_vals):
                    if ci <= 2:
                        ws_cmp.write(ridx, ci, v, fmt['center'])
                    elif ci <= 2 + len(analytes):
                        ws_cmp.write(ridx, ci, v if v is not None else '', fmt['corr'])
                    else:
                        ws_cmp.write(ridx, ci, v if v is not None else '', fmt['factor'])

            COLS_PER_ANALYTE = 19
            table_gap_rows   = 3
            graph_start_row = len(sorted_common) + 4
            row_cursor = graph_start_row

            for pair_idx, (s1, s2) in enumerate(sorted_common, start=1):
                total_cols = COLS_PER_ANALYTE * len(analytes)
                ws_cmp.merge_range(row_cursor, 0, row_cursor, min(total_cols-1, 50),
                                   f"Common Pair #{pair_idx}: {s1} vs {s2}",
                                   fmt['title'])
                row_cursor += 1

                max_row_after = row_cursor

                for a_idx, analyte in enumerate(analytes):
                    col_offset = a_idx * COLS_PER_ANALYTE
                    corr, pf   = lookup.get((s1, s2, analyte), (0, np.nan))
                    mat        = analyte_mats[analyte]
                    times      = analyte_pivots[analyte].index.values
                    v1         = mat.loc[s1].values
                    v2         = mat.loc[s2].values

                    new_row = write_pair_block(
                        ws=ws_cmp, row_cursor=row_cursor, col_offset=col_offset,
                        s1=s1, s2=s2, corr=corr, prop_factor=pf,
                        analyte=analyte, v1=v1, v2=v2, times=times,
                        fmt=fmt, serial_idx=pair_idx
                    )
                    if new_row > max_row_after:
                        max_row_after = new_row

                row_cursor = max_row_after + table_gap_rows

    workbook.close()
    output_buffer.seek(0)
    status.success(f"Done! {len(analytes)} analyte(s) processed, {sum(len(v) for v in analyte_pairs.values())} similar pair(s) found across all analytes.")
    return output_buffer, summary_rows_for_preview


if uploaded_file is not None:
    if st.button("🚀 Run Analysis", type="primary"):
        with st.spinner("Reading file..."):
            df = pd.read_excel(uploaded_file)

        excel_buffer, summary_preview = run_analysis(df, corr_thresh)

        if summary_preview:
            st.subheader("Summary Preview")
            preview_df = pd.DataFrame(
                summary_preview,
                columns=["Serial No.", "Analyte", "Profile1", "Profile2", "Correlation", "Proportionality Factor"]
            )
            st.dataframe(preview_df, use_container_width=True)
        else:
            st.warning("No similar pairs found at this correlation threshold. Try lowering it from the sidebar.")

        st.download_button(
            label="📥 Download Excel Report",
            data=excel_buffer,
            file_name="pk_similarity_results.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
else:
    st.info("👆 Upload your Excel file (columns: Analyte, SubjectID, Time/Timepoint, Concentration) to begin.")
