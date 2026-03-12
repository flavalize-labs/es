import streamlit as st
import pandas as pd
import os
from io import BytesIO
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

# ===============================
# CONFIG
# ===============================
st.set_page_config(page_title="Scoring Performance Dashboard", layout="wide")
st.title("📊 Scoring Performance Dashboard")

# ===============================
# REQUIRED FILE LIST
# ===============================
REQUIRED_FILES = {
    "AWC.xlsx": "AWC_MA (AutoUpdate)(JoinSLA)(FIX)",
    "ES.xlsx": "Escore_new",
    "OneME.xlsx": "One_ME_History"
}

missing_files = []

for file_name in REQUIRED_FILES.keys():
    if not os.path.exists(file_name):
        missing_files.append(REQUIRED_FILES[file_name])

if missing_files:
    st.error("⚠️ File berikut belum tersedia atau salah nama:")
    for f in missing_files:
        st.write(f"- {f}")
    st.stop()

# ===============================
# LOAD DATA
# ===============================
df_awc = pd.read_excel("AWC.xlsx")
df_escore = pd.read_excel("ES.xlsx")
df_oneme = pd.read_excel("OneME.xlsx")

df_awc.columns = df_awc.columns.str.strip()
df_escore.columns = df_escore.columns.str.strip()
df_oneme.columns = df_oneme.columns.str.strip()

# ===============================
# AWC LAST STATUS
# ===============================
df_awc["action_on"] = pd.to_datetime(df_awc["action_on"], errors="coerce")
df_awc = df_awc.dropna(subset=["action_on"])

idx = df_awc.groupby("apps_id")["action_on"].idxmax()
df_last = df_awc.loc[idx]

df_awc_master = df_last.rename(columns={
    "apps_id": "APPID",
    "apps_status": "AWC_apps_status"
})[["APPID","AWC_apps_status"]]

# ===============================
# ESCORE BASE
# ===============================
df_escore_base = df_escore[
    ["APPID","Nama_Konsumen","Produk","BranchName","Initiation_Date",
     "Realisasi_Date","FinalScoring"]
].copy()

df_escore_base["Initiation_Date"] = pd.to_datetime(
    df_escore_base["Initiation_Date"], errors="coerce"
)

# ===============================
# JOIN MASTER
# ===============================
df_oneme_master = df_oneme.rename(columns={
    "FACT_FINAL_STATUS_ONE_ME.APPID": "APPID",
    "FACT_FINAL_STATUS_ONE_ME.STATUS": "OneME_STATUS"
})[["APPID","OneME_STATUS"]]

df_master = (
    df_escore_base
    .merge(df_awc_master, on="APPID", how="left")
    .merge(df_oneme_master, on="APPID", how="left")
)

# ===============================
# SIDEBAR SECTION
# ===============================
available_months = sorted(
    df_master["Initiation_Date"]
    .dropna()
    .dt.to_period("M")
    .unique()
)

available_months = [str(m) for m in available_months]

selected_month = st.sidebar.selectbox(
    "Pilih Year-Month:",
    options=available_months,
    index=len(available_months) - 1
)
#-----------------------------------
st.sidebar.header("📥 Download & Data Control")

def convert_to_excel(df):
    wb = Workbook()
    ws = wb.active
    for r in dataframe_to_rows(df, index=False, header=True):
        ws.append(r)
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output

st.sidebar.download_button(
    "📥 Download Data Join (MASTER_JOIN.xlsx)",
    convert_to_excel(df_master),
    file_name="MASTER_JOIN.xlsx"
)

st.sidebar.markdown("---")
st.sidebar.subheader("📌 Disclaimer")

st.sidebar.markdown("""
Dashboard ini menggunakan file berikut:

1. **AWC_MA (AutoUpdate)(JoinSLA)(FIX)**  
2. **Escore_new**  
3. **One_ME_History**

Pastikan:
- Format kolom tidak berubah
- Nama kolom sesuai template
- Data versi terbaru
- Tidak ada duplicate APPID pada file sumber

Jika terjadi perbedaan angka, lakukan validasi pada file sumber terlebih dahulu.
""")

# ===============================
# CLEANING
# ===============================
df_master["AWC_apps_status"] = (
    df_master["AWC_apps_status"]
    .replace(["", "-", "NAN", "NONE"], None)
)

df_master["AWC_apps_status"] = (
    df_master["AWC_apps_status"]
    .str.upper()
    .str.strip()
)

df_master["OneME_STATUS"] = (
    df_master["OneME_STATUS"]
    .astype(str)
    .str.upper()
    .str.strip()
)

df_master["Realisasi_clean"] = df_master["Realisasi_Date"].astype(str).str.strip()
df_master["Is_Realisasi"] = ~df_master["Realisasi_clean"].isin(["-","","nan"])
df_master["Month"] = df_master["Initiation_Date"].dt.to_period("M").astype(str)

df_master["Realisasi_Date"] = pd.to_datetime(
    df_master["Realisasi_Date"], errors="coerce"
)

df_master["Initiation_Month"] = (
    df_master["Initiation_Date"].dt.to_period("M").astype(str)
)

df_master["Realisasi_Month"] = (
    df_master["Realisasi_Date"].dt.to_period("M").astype(str)
)

df_master["Is_Cross_Month"] = (
    (df_master["Realisasi_Date"].notna()) &
    (df_master["Initiation_Month"] != df_master["Realisasi_Month"])
)

df_master["Closing_Days"] = (
    df_master["Realisasi_Date"] - df_master["Initiation_Date"]
).dt.days
# ===============================
# STATUS MAPPING
# ===============================
MA_STATUS = {
    "IN_PROGRESS": [
        "APPROVE",
        "BM_APPROVE",
        "AWC",
        "AWC COMPLETED",
        "FINAL APPROVED",
        "PENDING CA"
    ],
    "REJECT": ["REJECT"],
    "CANCEL": ["CANCEL"]
}

ME_STATUS = {
    "REJECT": [
        "CHECK_PRESCREENING_REQUEST_DENIED",
        "RECOMMENDATION_DENIED",
        "BM_REJECT",
        "CHECKER_REJECT"
    ],
    "CANCEL": [
        "CMO_CANCEL_INITIATION"
    ]
}

# ===============================
# DASHBOARD PER PRODUK
# ===============================
produk_list = ["CS NEW","CS USED","KKB","DS"]
scoring_list = ["Approve 1","Approve 2","Reguler 1","Reguler 2"]

tabs = st.tabs(produk_list)

for idx_tab, produk in enumerate(produk_list):

    with tabs[idx_tab]:

        df_produk = df_master[df_master["Produk"] == produk].copy()
        if df_produk.empty:
            st.warning("Tidak ada data.")

        latest_month = selected_month
        prev_month = (pd.Period(selected_month) - 1).strftime("%Y-%m")

        df_latest = df_produk[df_produk["Month"] == selected_month]
        df_prev = df_produk[df_produk["Month"] == prev_month]

        # TOTAL HIT
        with st.expander("📌 Total Hit per Scoring", expanded=False):
            cols_total = st.columns(4)
            for i, scoring in enumerate(scoring_list):
                df_sc = df_latest[df_latest["FinalScoring"] == scoring]
                total_hit = len(df_sc)
                cols_total[i].metric(f"{scoring} ({latest_month})", f"{total_hit}")
                cols_total[i].caption("Total APPID")

        # APPROVAL RATE (MoM)
        with st.expander("📊 Approval Rate", expanded=True):
            cols = st.columns(4)
            for i, scoring in enumerate(scoring_list):

                df_sc_latest = df_latest[df_latest["FinalScoring"] == scoring]
                df_sc_prev = df_prev[df_prev["FinalScoring"] == scoring]

                total_latest = len(df_sc_latest)
                total_prev = len(df_sc_prev)

                real_latest = df_sc_latest["Is_Realisasi"].sum()
                real_prev = df_sc_prev["Is_Realisasi"].sum()

                rate_latest = round(real_latest/total_latest*100,2) if total_latest>0 else 0
                rate_prev = round(real_prev/total_prev*100,2) if total_prev>0 else 0
                delta = round(rate_latest-rate_prev,2)

                cols[i].metric(
                    f"{scoring} ({latest_month})",
                    f"{rate_latest} %",
                    f"{delta} % vs {prev_month}"
                )
                cols[i].caption(f"Realisasi: {real_latest}")

        # ===============================
        # IN PROGRESS
        # ===============================
        with st.expander("⏳ In Progress", expanded=False):

            st.markdown("### MA")

            cols_ma = st.columns(4)

            for i, scoring in enumerate(scoring_list):

                df_sc = df_latest[df_latest["FinalScoring"] == scoring]
                total = len(df_sc)

                ma_count = df_sc[
                    (df_sc["AWC_apps_status"].isin(MA_STATUS["IN_PROGRESS"]))
                    &
                    (df_sc["Is_Realisasi"] == False)].shape[0]

                rate = round(ma_count / total * 100, 2) if total > 0 else 0

                cols_ma[i].metric(
                    f"{scoring} ({latest_month})",
                    f"{rate} %"
                )

                cols_ma[i].caption(f"MA In Progress: {ma_count}")

            st.markdown("### ME")

            ME_BM = [
                "CHECK_PRESCREENING_REQUEST_APPROVED",
                "RECOMMENDATION APPROVED",
                "RECOMMENDATION",
                "CHECK_PRESCREENING_REQUEST"
            ]

            ME_CHECKER = [
                "CHECKER",
                "CHECKER_PENDING",
                "CHECKER DONE"
            ]

            for layer_name in ["CMO", "BM", "Checker"]:

                st.markdown(f"#### {layer_name}")
                cols_me = st.columns(4)

                for i, scoring in enumerate(scoring_list):

                    df_sc = df_latest[df_latest["FinalScoring"] == scoring]
                    total = len(df_sc)

                    base_filter = (
                        (df_sc["Is_Realisasi"] == False)
                        &
                        (df_sc["AWC_apps_status"].isna())
                        &
                        (~df_sc["OneME_STATUS"].isin(
                            ME_STATUS["REJECT"] + ME_STATUS["CANCEL"]
                        ))
                    )

                    if layer_name == "BM":
                        layer_filter = df_sc["OneME_STATUS"].isin(ME_BM)

                    elif layer_name == "Checker":
                        layer_filter = df_sc["OneME_STATUS"].isin(ME_CHECKER)

                    else:  # CMO = ELSE
                        layer_filter = (
                            ~df_sc["OneME_STATUS"].isin(ME_BM + ME_CHECKER)
                        )

                    me_count = df_sc[base_filter & layer_filter].shape[0]

                    rate = round(me_count / total * 100, 2) if total > 0 else 0

                    cols_me[i].metric(
                        f"{scoring} ({latest_month})",
                        f"{rate} %"
                    )

                    cols_me[i].caption(f"{me_count} cases")

        # ===============================
        # REJECT
        # ===============================
        with st.expander("🚨 Reject", expanded=False):

            st.markdown("### MA")
            cols_ma = st.columns(4)

            for i, scoring in enumerate(scoring_list):

                df_sc = df_latest[df_latest["FinalScoring"] == scoring]
                total = len(df_sc)

                ma_count = df_sc[
                    df_sc["AWC_apps_status"].isin(MA_STATUS["REJECT"])
                ].shape[0]

                rate = round(ma_count / total * 100, 2) if total > 0 else 0

                cols_ma[i].metric(
                    f"{scoring} ({latest_month})",
                    f"{rate} %"
                )

                cols_ma[i].caption(f"MA Reject: {ma_count}")


            st.markdown("### ME")
            cols_me = st.columns(4)

            for i, scoring in enumerate(scoring_list):

                df_sc = df_latest[df_latest["FinalScoring"] == scoring]
                total = len(df_sc)

                me_count = df_sc[
                    df_sc["OneME_STATUS"].isin(ME_STATUS["REJECT"])
                ].shape[0]

                rate = round(me_count / total * 100, 2) if total > 0 else 0

                cols_me[i].metric(
                    f"{scoring} ({latest_month})",
                    f"{rate} %"
                )

                cols_me[i].caption(f"ME Reject: {me_count}")

        # ===============================
        # CANCEL
        # ===============================
        with st.expander("❌ Cancel", expanded=False):

            st.markdown("### MA")
            cols_ma = st.columns(4)

            for i, scoring in enumerate(scoring_list):

                df_sc = df_latest[df_latest["FinalScoring"] == scoring]
                total = len(df_sc)

                ma_count = df_sc[
                    df_sc["AWC_apps_status"].isin(MA_STATUS["CANCEL"])
                ].shape[0]

                rate = round(ma_count / total * 100, 2) if total > 0 else 0

                cols_ma[i].metric(
                    f"{scoring} ({latest_month})",
                    f"{rate} %"
                )

                cols_ma[i].caption(f"MA Cancel: {ma_count}")


            st.markdown("### ME")
            cols_me = st.columns(4)

            for i, scoring in enumerate(scoring_list):

                df_sc = df_latest[df_latest["FinalScoring"] == scoring]
                total = len(df_sc)

                me_count = df_sc[
                    df_sc["OneME_STATUS"].isin(ME_STATUS["CANCEL"])
                ].shape[0]

                rate = round(me_count / total * 100, 2) if total > 0 else 0

                cols_me[i].metric(
                    f"{scoring} ({latest_month})",
                    f"{rate} %"
                )

                cols_me[i].caption(f"ME Cancel: {me_count}")

        # ===============================
        # SUMMARY REAL VS BELUM REAL
        # ===============================
        st.markdown("---")
        st.subheader(f"📊 Summary Realisasi vs Belum Realisasi ({latest_month})")

        col_real, col_not = st.columns(2)

        with col_real:
            st.markdown("### ✅ Realisasi")
            st.dataframe(
                df_latest[df_latest["Is_Realisasi"]]
                .groupby("FinalScoring")["APPID"]
                .count()
                .reindex(scoring_list)
                .fillna(0)
                .reset_index(),
                use_container_width=True
            )

        with col_not:
            st.markdown("### ❌ Belum Realisasi")

            df_not_real = df_latest[
                (~df_latest["Is_Realisasi"])  # belum realisasi
                &
                (~df_latest["AWC_apps_status"].isin(
                    MA_STATUS["REJECT"] + MA_STATUS["CANCEL"]
                ))
                &
                (~df_latest["OneME_STATUS"].isin(
                    ME_STATUS["REJECT"] + ME_STATUS["CANCEL"]
                ))
            ]

            st.dataframe(
                df_not_real
                .groupby("FinalScoring")["APPID"]
                .count()
                .reindex(scoring_list)
                .fillna(0)
                .reset_index(),
                use_container_width=True
            )

        with st.expander("📊 Cross-Month Approval KPI", expanded=False):

            cols_kpi = st.columns(4)

            for i, scoring in enumerate(scoring_list):

                df_sc = df_latest[
                    (df_latest["FinalScoring"] == scoring)
                    & (df_latest["Is_Realisasi"])
                ]

                total_real = len(df_sc)

                cross_count = df_sc[df_sc["Is_Cross_Month"]].shape[0]

                rate = round(cross_count / total_real * 100, 2) if total_real > 0 else 0

                cols_kpi[i].metric(
                    f"{scoring}",
                    f"{rate} %"
                )

                cols_kpi[i].caption(f"{cross_count} dari {total_real} realisasi")

        with st.expander("📋 Detail Cross-Month Realisasi", expanded=False):

            for scoring in scoring_list:

                df_sc_detail = df_produk[
                    (df_produk["FinalScoring"] == scoring)
                    & (df_produk["Is_Cross_Month"])
                    & (df_produk["Is_Realisasi"])
                    & (df_produk["Realisasi_Month"] == selected_month)
                ]

                if not df_sc_detail.empty:
                    st.markdown(f"### {scoring} ({len(df_sc_detail)} cases)")

                    st.dataframe(
                        df_sc_detail[[
                            "APPID",
                            "Initiation_Date",
                            "Realisasi_Date",
                            "Closing_Days"
                        ]].sort_values("Realisasi_Date"),
                        use_container_width=True
                    )

        # ===============================
        # MASKING SCORING UNTUK MATRIX
        # ===============================
        df_latest["FinalScoring_Group"] = df_latest["FinalScoring"]

        df_latest.loc[
            df_latest["FinalScoring"].isin(["-", "Reject"]),
            "FinalScoring_Group"
        ] = "In Progress"

        # ===============================
        # DISTRIBUSI OneME STATUS x SCORING (DISTINCT)
        # ===============================
        st.markdown("---")
        st.subheader("📊 Distribusi OneME Status x Scoring (Distinct APPID)")

        # Masking scoring
        df_latest["FinalScoring_Group"] = df_latest["FinalScoring"]
        df_latest.loc[
            df_latest["FinalScoring"].isin(["-", "Reject"]),
            "FinalScoring_Group"
        ] = "In Progress"

        scoring_full = [
            "Approve 1","Approve 2",
            "Reguler 1","Reguler 2",
            "Reject 1","Reject 2",
            "In Progress"
        ]

        df_oneme_matrix = (
            df_latest[
                df_latest["FinalScoring_Group"].isin(scoring_full)
            ][["APPID","OneME_STATUS","FinalScoring_Group"]]
            .drop_duplicates(subset=["APPID"])
        )

        # Buang status kosong
        df_oneme_matrix["OneME_STATUS"] = (
            df_oneme_matrix["OneME_STATUS"]
            .replace(["NAN",""], None)
        )

        df_oneme_matrix = df_oneme_matrix[
            df_oneme_matrix["OneME_STATUS"].notna()
        ]

        # Pivot
        one_me_matrix = (
            df_oneme_matrix
            .pivot_table(
                index="OneME_STATUS",
                columns="FinalScoring_Group",
                values="APPID",
                aggfunc="nunique",
                fill_value=0
            )
            .reindex(columns=scoring_full)
            .fillna(0)
        )

        # Tambah total
        one_me_matrix["Total"] = one_me_matrix.sum(axis=1)

        # Sorting
        one_me_matrix = one_me_matrix.sort_values("Total", ascending=False)

        st.dataframe(one_me_matrix, use_container_width=True)

        # ===============================
        # TOP 10 BRANCH BY TOTAL SCORING
        # ===============================
        st.markdown("---")
        st.subheader("🏆 Top 10 Branch by Total Scoring (Approve & Reguler)")

        scoring_target = ["Approve 1","Approve 2","Reguler 1","Reguler 2"]

        target_status = [
            "CHECK_PRESCREENING_REQUEST",
            "CHECK_PRESCREENING_REQUEST_DENIED"
        ]

        df_branch = (
            df_latest[
                (df_latest["FinalScoring"].isin(scoring_target))
                &
                (df_latest["OneME_STATUS"].isin(target_status))
            ][["APPID","BranchName","FinalScoring"]]
            .drop_duplicates(subset=["APPID"])
        )

        branch_summary = (
            df_branch
            .pivot_table(
                index="BranchName",
                columns="FinalScoring",
                values="APPID",
                aggfunc="nunique",
                fill_value=0
            )
        )

        # Pastikan semua kolom scoring ada
        for sc in scoring_target:
            if sc not in branch_summary.columns:
                branch_summary[sc] = 0

        branch_summary["Total"] = branch_summary[scoring_target].sum(axis=1)

        branch_summary = (
            branch_summary
            .sort_values("Total", ascending=False)
            .head(10)
        )

        st.dataframe(branch_summary, use_container_width=True)

        # ===============================
        # DETAIL TOP 10 BRANCH
        # ===============================

        st.markdown("### 📋 Detail Data Top 10 Branch")

        top10_branch_list = branch_summary.index.tolist()

        df_top10_detail = df_latest[
            (df_latest["BranchName"].isin(top10_branch_list)) &
            (df_latest["FinalScoring"].isin(scoring_target)) &
            (df_latest["OneME_STATUS"].isin(target_status))
        ][[
            "APPID",
            "Nama_Konsumen",
            "BranchName",
            "Produk",
            "FinalScoring",
            "Initiation_Date",
            "Realisasi_Date",
            "OneME_STATUS",
            "AWC_apps_status"
        ]].drop_duplicates(subset=["APPID"])

        st.dataframe(
            df_top10_detail.sort_values(["BranchName","FinalScoring"]),
            use_container_width=True
        )