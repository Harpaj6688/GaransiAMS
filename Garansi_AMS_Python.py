import io
from datetime import datetime
import numpy as np
import pandas as pd
import plotly.express as px
import pydeck as pdk
import streamlit as st

# Konfigurasi Halaman Streamlit
st.set_page_config(
    page_title="Dashboard Tracking Garansi AMS", page_icon="📦", layout="wide"
)
# --- CSS SCOREBOARD CARD (BERLAKU UNTUK SEMUA TAB) ---
st.markdown(
    """
    <style>
    /* Kotak Card untuk semua st.metric */
    div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 16px 18px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
        height: 100%;
        min-height: 120px;
        display: flex;
        flex-direction: column;
        justify-content: center;
        transition: all 0.2s ease-in-out;
    }

    /* Efek hover halus */
    div[data-testid="stMetric"]:hover {
        border-color: #94A3B8;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.10);
        transform: translateY(-2px);
    }

    /* Rapihin label & angka di dalam kotak */
    div[data-testid="stMetricLabel"] {
        font-size: 0.90rem;
        font-weight: 600;
        color: #475569;
    }
    div[data-testid="stMetricValue"] {
        font-size: 2rem;
        font-weight: 700;
        color: #0F172A;
    }

    /* Org-chart connector untuk breakdown Remarks Proses Pengiriman */
    .org-wrap {
        margin-top: 6px;
        margin-bottom: 12px;
        overflow-x: auto;
    }
    .org-grid {
        display: grid;
        grid-template-columns: repeat(5, minmax(160px, 1fr));
        gap: 14px;
        align-items: start;
    }
    .org-branch {
        display: flex;
        flex-direction: column;
        align-items: center;
    }
    .org-drop {
        width: 2px;
        height: 18px;
        background: #94A3B8;
    }
    .org-children-wrap {
        position: relative;
        width: 100%;
        padding-top: 14px;
        display: flex;
        gap: 10px;
        justify-content: center;
    }
    .org-children-wrap.two::before {
        content: "";
        position: absolute;
        top: 0;
        left: 25%;
        right: 25%;
        height: 2px;
        background: #94A3B8;
    }
    .org-child {
        position: relative;
        flex: 1;
        display: flex;
        flex-direction: column;
        align-items: center;
    }
    .org-children-wrap.two .org-child::before {
        content: "";
        position: absolute;
        top: -14px;
        left: 50%;
        width: 2px;
        height: 14px;
        background: #94A3B8;
    }
    .org-node {
        width: 100%;
        background: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        padding: 10px 12px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
    }
    .org-node-title {
        font-size: 0.76rem;
        font-weight: 700;
        color: #334155;
        line-height: 1.25;
        margin-bottom: 4px;
    }
    .org-node-val {
        font-size: 1.35rem;
        font-weight: 800;
        color: #0F172A;
        line-height: 1.15;
    }
    .org-node-sub {
        font-size: 0.73rem;
        color: #64748B;
        margin-top: 3px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("📦 Dashboard Tracking & Monitoring Garansi AMS")
st.markdown(
    "Aplikasi pemantauan status garansi, approval, dan pengiriman material"
    " secara terpusat."
)

# --- CONFIGURASI FILE PATH ---
EXCEL_FILE_PATH = "Garansi_AMS.xlsx"


@st.cache_data(ttl=600)
def load_data_from_path(file_path):
  try:
    xls = pd.ExcelFile(file_path)
    sheet_names = xls.sheet_names

    df_claim = (
        pd.read_excel(xls, sheet_name="Claim")
        if "Claim" in sheet_names
        else pd.DataFrame()
    )
    df_manual = (
        pd.read_excel(xls, sheet_name="Manual")
        if "Manual" in sheet_names
        else pd.DataFrame()
    )
    df_engpar = (
        pd.read_excel(xls, sheet_name="Engpar")
        if "Engpar" in sheet_names
        else pd.DataFrame()
    )

    return df_claim, df_manual, df_engpar, True
  except Exception as e:
    return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), False


# Memuat data secara otomatis dari file Excel
df_claim, df_manual, df_engpar, is_loaded = load_data_from_path(EXCEL_FILE_PATH)

if is_loaded:
  st.success("✅ Data garansi berhasil dimuat otomatis dari repository!")

  # Preprocessing Tanggal & Koordinat untuk Manual & Engpar
  today = pd.to_datetime(datetime.today().date())

  # --- AMBIL TANGGAL CREATED DARI SHEET CLAIM & MERGE KE MANUAL ---
  if not df_claim.empty and not df_manual.empty:
    claim_date_col = None
    for col in df_claim.columns:
      col_lower = col.lower()
      if "date" in col_lower or "tanggal" in col_lower or "created" in col_lower:
        claim_date_col = col
        break

    if not claim_date_col and len(df_claim.columns) > 0:
      claim_date_col = df_claim.columns[0]

    join_key = None
    for key in ["Pre Approval Cert#", "Site Id", "Cert#"]:
      if key in df_claim.columns and key in df_manual.columns:
        join_key = key
        break

    if claim_date_col and join_key:
      df_claim_temp = df_claim[[join_key, claim_date_col]].drop_duplicates(
          subset=[join_key]
      )

      # PARSING TANGGAL SERVER (Format DD-MM-YYYY dengan dayfirst=True)
      df_claim_temp["Date_Created_dt"] = pd.to_datetime(
          df_claim_temp[claim_date_col], dayfirst=True, errors="coerce"
      )

      df_manual = df_manual.merge(
          df_claim_temp[[join_key, "Date_Created_dt"]],
          on=join_key,
          how="left",
      )

  if not df_manual.empty:
    if "Date_Created_dt" not in df_manual.columns:
      df_manual["Date_Created_dt"] = pd.to_datetime(today)

    df_manual["Aging_Created_Days"] = (
        today - df_manual["Date_Created_dt"]
    ).dt.days

    if "Date Pengiriman MSS" in df_manual.columns:
      df_manual["Date_MSS_dt"] = pd.to_datetime(
          df_manual["Date Pengiriman MSS"], dayfirst=True, errors="coerce"
      )
      df_manual["Aging_MSS_Days"] = (today - df_manual["Date_MSS_dt"]).dt.days
    else:
      df_manual["Aging_MSS_Days"] = np.nan

    if "Date Pengiriman KSO" in df_manual.columns:
      df_manual["Date_KSO_dt"] = pd.to_datetime(
          df_manual["Date Pengiriman KSO"], dayfirst=True, errors="coerce"
      )
      df_manual["Aging_KSO_Days"] = (today - df_manual["Date_KSO_dt"]).dt.days
    else:
      df_manual["Aging_KSO_Days"] = np.nan

    # Merge Koordinat jika ada di Sheet Engpar
    if not df_engpar.empty and "Site Id" in df_manual.columns:
      lat_col = [c for c in df_engpar.columns if "lat" in c.lower()]
      lon_col = [
          c
          for c in df_engpar.columns
          if "lon" in c.lower() or "long" in c.lower()
      ]
      if lat_col and lon_col and "Site Id" in df_engpar.columns:
        df_manual = df_manual.merge(
            df_engpar[["Site Id", lat_col[0], lon_col[0]]].drop_duplicates(
                "Site Id"
            ),
            on="Site Id",
            how="left",
        )
        df_manual.rename(
            columns={lat_col[0]: "latitude", lon_col[0]: "longitude"},
            inplace=True,
        )

  # --- TAB NAVIGASI UTAMA (Hanya 3 Tab Fungsional) ---
  tab1, tab2, tab3 = st.tabs([
      "📊 Dashboard Approval (Claim)",
      "🚚 Dashboard Pengiriman (Manual)",
      "📈 Executive Summary",
  ])

  # =========================================================================
  # --- TAB 1: DASHBOARD APPROVAL ---
  # =========================================================================
  with tab1:
    st.subheader(
        "📊 Dashboard Proses Approval & Statistik Claim (Sheet Claim)"
    )

    if not df_claim.empty:
      total_tiket = len(df_claim)
      status_col = (
          "Overall Status"
          if "Overall Status" in df_claim.columns
          else ("Request Status" if "Request Status" in df_claim.columns else None)
      )

      rejected_cnt = 0
      canceled_cnt = 0
      in_progress_cnt = total_tiket

      if status_col:
        rejected_cnt = (
            df_claim[status_col]
            .astype(str)
            .str.contains("Reject", case=False, na=False)
            .sum()
        )
        canceled_cnt = (
            df_claim[status_col]
            .astype(str)
            .str.contains("Cancel", case=False, na=False)
            .sum()
        )
        in_progress_cnt = total_tiket - (rejected_cnt + canceled_cnt)

      m1, m2, m3, m4 = st.columns(4)
      m1.metric("Total Tiket", total_tiket)
      m2.metric("In Progress", int(in_progress_cnt))
      m3.metric("Rejected", int(rejected_cnt))
      m4.metric("Canceled", int(canceled_cnt))

      st.divider()

      st.markdown(
          "### 📈 Grafik Analisis Berdasarkan Provinsi (Treemap) & Top Material"
      )
      col_c1, col_c2 = st.columns(2)

      with col_c1:
        join_key_chart = None
        for key in ["Pre Approval Cert#", "Site Id", "Cert#"]:
          if (
              not df_manual.empty
              and key in df_claim.columns
              and key in df_manual.columns
          ):
            join_key_chart = key
            break

        if not df_manual.empty and join_key_chart:
          manual_ref_cols = [join_key_chart]
          prov_col_found = next(
              (
                  c
                  for c in ["Provinsi", "Province", "Prov"]
                  if c in df_manual.columns
              ),
              None,
          )
          scope_col_found = next(
              (
                  c
                  for c in ["Scope", "Kategori Scope", "Scope Pekerjaan"]
                  if c in df_manual.columns
              ),
              None,
          )

          if prov_col_found:
            manual_ref_cols.append(prov_col_found)
          if scope_col_found:
            manual_ref_cols.append(scope_col_found)

          if prov_col_found:
            df_chart_merged = df_claim.merge(
                df_manual[manual_ref_cols].drop_duplicates(
                    subset=[join_key_chart]
                ),
                on=join_key_chart,
                how="left",
            )

            if not scope_col_found:
              scope_col_found = next(
                  (
                      c
                      for c in [
                          "Scope",
                          "Kategori Scope",
                          "Scope Pekerjaan",
                      ]
                      if c in df_chart_merged.columns
                  ),
                  None,
              )
              if not scope_col_found:
                df_chart_merged["Scope_Default"] = "General Scope"
                scope_col_found = "Scope_Default"

            if status_col in df_chart_merged.columns:
              is_cancel_or_reject = (
                  df_chart_merged[status_col]
                  .astype(str)
                  .str.contains("Cancel|Reject", case=False, na=False)
              )
              df_chart_merged.loc[is_cancel_or_reject, scope_col_found] = (
                  "REJECTED / CANCELED"
              )

            qty_col = next(
                (
                    c
                    for c in ["Quantity", "Qty", "Jumlah"]
                    if c in df_chart_merged.columns
                ),
                None,
            )

            if qty_col:
              df_chart_merged[qty_col] = pd.to_numeric(
                  df_chart_merged[qty_col], errors="coerce"
              ).fillna(1)
              df_grouped_prov = (
                  df_chart_merged.groupby([prov_col_found, scope_col_found])
                  .agg(
                      Jumlah_Tiket=(join_key_chart, "count"),
                      Total_Material=(qty_col, "sum"),
                  )
                  .reset_index()
              )
            else:
              df_grouped_prov = (
                  df_chart_merged.groupby([prov_col_found, scope_col_found])
                  .agg(Jumlah_Tiket=(join_key_chart, "count"))
                  .reset_index()
              )
              df_grouped_prov["Total_Material"] = df_grouped_prov[
                  "Jumlah_Tiket"
              ]

            df_grouped_prov = df_grouped_prov.rename(
                columns={prov_col_found: "Provinsi", scope_col_found: "Scope"}
            )

            prov_summary = (
                df_grouped_prov.groupby("Provinsi")
                .agg(
                    Total_Tiket=("Jumlah_Tiket", "sum"),
                    Total_Mat=("Total_Material", "sum"),
                )
                .reset_index()
            )

            prov_name_mapping = {}
            for _, row in prov_summary.iterrows():
              p_raw = row["Provinsi"]
              p_formatted = f"{str(p_raw).upper()} | {int(row['Total_Tiket'])} Tiket, {int(row['Total_Mat'])} Material"
              prov_name_mapping[p_raw] = p_formatted

            df_grouped_prov["Provinsi_Label"] = df_grouped_prov["Provinsi"].map(
                prov_name_mapping
            )
            df_grouped_prov["Visual_Size"] = df_grouped_prov[
                "Jumlah_Tiket"
            ].apply(lambda x: max(x, 10))

            color_map = {
                "Power": "#59A14F",
                "BTS": "#4E79A7",
                "Transmission": "#9CC2E5",
                "Transmisi": "#9CC2E5",
                "Tower": "#4B9CD3",
                "REJECTED / CANCELED": "#E15759",
            }

            fig_treemap = px.treemap(
                df_grouped_prov,
                path=["Provinsi_Label", "Scope"],
                values="Visual_Size",
                color="Scope",
                color_discrete_map=color_map,
                title="<b>Distribusi Tiket per Provinsi & Scope (Treemap)</b>",
                custom_data=["Jumlah_Tiket", "Total_Material"],
            )

            fig_treemap.update_traces(
                textinfo="label+value",
                texttemplate=(
                    "<b>%{label}</b><br>%{customdata[0]} Tiket | %{customdata[1]}"
                    " Mat"
                ),
                hovertemplate=(
                    "<b>Provinsi / Scope:</b> %{label}<br><b>Jumlah Tiket:</b>"
                    " %{customdata[0]} Tiket<br><b>Total Material:</b>"
                    " %{customdata[1]} Material"
                ),
                marker=dict(line=dict(width=1.5, color="white")),
            )

            fig_treemap.update_layout(
                template="plotly_white",
                paper_bgcolor="white",
                plot_bgcolor="white",
                margin=dict(t=40, b=20, l=10, r=10),
                height=480,
            )

            st.plotly_chart(fig_treemap, use_container_width=True)
          else:
            st.info("Kolom 'Provinsi' tidak ditemukan di dalam Sheet Manual.")
        else:
          st.info(
              "Sheet Manual kosong atau tidak ada key yang cocok untuk merge"
              " data provinsi."
          )

      with col_c2:
        if "Material" in df_claim.columns:
          mat_counts = (
              df_claim["Material"].value_counts().head(7).reset_index()
          )
          mat_counts.columns = ["Material", "Jumlah"]
          fig_bar_claim = px.bar(
              mat_counts,
              x="Jumlah",
              y="Material",
              orientation="h",
              title="<b>Top 7 Material Claim (Bar Chart)</b>",
              color="Jumlah",
              color_continuous_scale="Blues",
          )
          fig_bar_claim.update_traces(
              texttemplate="%{x}", textposition="outside"
          )
          fig_bar_claim.update_layout(
              yaxis=dict(autorange="reversed"),
              margin=dict(t=40, b=20, l=20, r=20),
          )
          st.plotly_chart(fig_bar_claim, use_container_width=True)

      st.divider()

      # Matriks Breakdown Mandiri per Fase
      st.markdown(
          "### 📋 Status Breakdown by Phase (Matriks Monitoring Approval)"
      )
      phase_col = (
          "Current Phase" if "Current Phase" in df_claim.columns else None
      )

      if phase_col:
        df_pa = df_claim[
            df_claim[phase_col].astype(str).str.strip().str.upper()
            == "PRE_APPROVAL"
        ]
        df_req = df_claim[
            df_claim[phase_col].astype(str).str.strip().str.upper()
            == "REQUEST_GARANSI"
        ]
        df_pbp = df_claim[
            df_claim[phase_col].astype(str).str.strip().str.upper()
            == "PERBAIKAN_ASSET"
        ]

        total_pa = len(df_pa)
        total_req = len(df_req)
        total_pbp = len(df_pbp)

        def get_count(sub_df, col_name, keyword):
          if col_name not in sub_df.columns:
            return 0
          return (
              sub_df[col_name]
              .astype(str)
              .str.strip()
              .str.lower()
              .str.contains(keyword.lower(), na=False)
              .sum()
          )

        pa_status_col = "Pre Approval Status"
        req_status_col = "Request Status"
        pbp_status_col = "Perbaikan Assets Status"

        pa_mss = get_count(df_pa, pa_status_col, "mss pending")
        pa_kso = get_count(df_pa, pa_status_col, "kso pending")
        pa_pmo = get_count(df_pa, pa_status_col, "pmo pending")
        pa_cancel = get_count(df_pa, pa_status_col, "cancel")
        pa_rej = get_count(df_pa, pa_status_col, "reject")
        pa_app = (
            max(0, total_pa - (pa_mss + pa_kso + pa_pmo + pa_cancel + pa_rej))
            if get_count(df_pa, pa_status_col, "approve") == 0
            else get_count(df_pa, pa_status_col, "approve")
        )

        pa_data = [
            {"Status / PIC": "Pre Approval (Total)", "Jumlah": total_pa},
            {"Status / PIC": "MSS Pending", "Jumlah": pa_mss},
            {"Status / PIC": "KSO Pending", "Jumlah": pa_kso},
            {"Status / PIC": "PMO Pending", "Jumlah": pa_pmo},
            {"Status / PIC": "Cancel", "Jumlah": pa_cancel},
            {"Status / PIC": "Reject", "Jumlah": pa_rej},
            {"Status / PIC": "Approved", "Jumlah": pa_app},
        ]

        req_mss_form = get_count(df_req, req_status_col, "mss pending form")
        req_mss_app = get_count(df_req, req_status_col, "mss pending approval")
        req_kso = get_count(df_req, req_status_col, "kso pending")
        req_pmo = get_count(df_req, req_status_col, "pmo pending")
        req_cancel = get_count(df_req, req_status_col, "cancel")
        req_rej = get_count(df_req, req_status_col, "reject")
        req_app = (
            max(
                0,
                total_req
                - (
                    req_mss_form
                    + req_mss_app
                    + req_kso
                    + req_pmo
                    + req_cancel
                    + req_rej
                ),
            )
            if get_count(df_req, req_status_col, "approve") == 0
            else get_count(df_req, req_status_col, "approve")
        )

        req_data = [
            {"Status / PIC": "Request Garansi (Total)", "Jumlah": total_req},
            {"Status / PIC": "MSS Pending Form", "Jumlah": req_mss_form},
            {"Status / PIC": "MSS Pending Approval", "Jumlah": req_mss_app},
            {"Status / PIC": "KSO Pending", "Jumlah": req_kso},
            {"Status / PIC": "PMO Pending", "Jumlah": req_pmo},
            {"Status / PIC": "Cancel", "Jumlah": req_cancel},
            {"Status / PIC": "Reject", "Jumlah": req_rej},
            {"Status / PIC": "Approved", "Jumlah": req_app},
        ]

        pbp_mss_form = get_count(df_pbp, pbp_status_col, "mss pending form")
        pbp_mss_app = get_count(df_pbp, pbp_status_col, "mss pending approval")
        pbp_kso = get_count(df_pbp, pbp_status_col, "kso pending")
        pbp_pmo = get_count(df_pbp, pbp_status_col, "pmo pending")
        pbp_pmo_head = get_count(df_pbp, pbp_status_col, "pmo head pending")
        pbp_bakti_head = get_count(df_pbp, pbp_status_col, "bakti head pending")
        pbp_bakti_ppk = get_count(df_pbp, pbp_status_col, "bakti ppk pending")
        pbp_cancel = get_count(df_pbp, pbp_status_col, "cancel")
        pbp_rej = get_count(df_pbp, pbp_status_col, "reject")
        pbp_app = (
            max(
                0,
                total_pbp
                - (
                    pbp_mss_form
                    + pbp_mss_app
                    + pbp_kso
                    + pbp_pmo
                    + pbp_pmo_head
                    + pbp_bakti_head
                    + pbp_bakti_ppk
                    + pbp_cancel
                    + pbp_rej
                ),
            )
            if get_count(df_pbp, pbp_status_col, "approve") == 0
            else get_count(df_pbp, pbp_status_col, "approve")
        )

        pbp_data = [
            {"Status / PIC": "Perbaikan Asset (Total)", "Jumlah": total_pbp},
            {"Status / PIC": "MSS Pending Form", "Jumlah": pbp_mss_form},
            {"Status / PIC": "MSS Pending Approval", "Jumlah": pbp_mss_app},
            {"Status / PIC": "KSO Pending", "Jumlah": pbp_kso},
            {"Status / PIC": "PMO Pending", "Jumlah": pbp_pmo},
            {"Status / PIC": "PMO Head Pending", "Jumlah": pbp_pmo_head},
            {"Status / PIC": "Bakti Head Pending", "Jumlah": pbp_bakti_head},
            {"Status / PIC": "Bakti PPK Pending", "Jumlah": pbp_bakti_ppk},
            {"Status / PIC": "Cancel", "Jumlah": pbp_cancel},
            {"Status / PIC": "Reject", "Jumlah": pbp_rej},
            {"Status / PIC": "Approved", "Jumlah": pbp_app},
        ]

        col_m1, col_m2, col_m3 = st.columns(3)
        with col_m1:
          st.markdown("##### 📌 Pre Approval")
          st.dataframe(
              pd.DataFrame(pa_data), use_container_width=True, hide_index=True
          )
        with col_m2:
          st.markdown("##### 📌 Request Garansi")
          st.dataframe(
              pd.DataFrame(req_data), use_container_width=True, hide_index=True
          )
        with col_m3:
          st.markdown("##### 📌 Perbaikan Asset")
          st.dataframe(
              pd.DataFrame(pbp_data), use_container_width=True, hide_index=True
          )

      else:
        st.info("Kolom 'Current Phase' tidak terdeteksi.")

      st.divider()

      # Drill-down & Pencarian
      st.markdown("### 🔍 Drill-Down & Pencarian Detail Data")
      col_f1, col_f2, col_f3 = st.columns(3)
      list_phases = (
          sorted(df_claim[phase_col].dropna().unique().tolist())
          if phase_col in df_claim.columns
          else []
      )
      with col_f1:
        selected_phase = st.selectbox(
            "1️⃣ Pilih Current Phase:", ["Semua Phase"] + list_phases
        )

      if selected_phase == "PRE_APPROVAL":
        dynamic_statuses = [
            "MSS Pending",
            "KSO Pending",
            "PMO Pending",
            "Cancel",
            "Reject",
            "Approved",
        ]
        target_status_col = "Pre Approval Status"
      elif selected_phase == "REQUEST_GARANSI":
        dynamic_statuses = [
            "MSS Pending Form",
            "MSS Pending Approval",
            "KSO Pending",
            "PMO Pending",
            "Cancel",
            "Reject",
            "Approved",
        ]
        target_status_col = "Request Status"
      elif selected_phase == "PERBAIKAN_ASSET":
        dynamic_statuses = [
            "MSS Pending Form",
            "MSS Pending Approval",
            "KSO Pending",
            "PMO Pending",
            "PMO Head Pending",
            "Bakti Head Pending",
            "Bakti PPK Pending",
            "Cancel",
            "Reject",
            "Approved",
        ]
        target_status_col = "Perbaikan Assets Status"
      else:
        target_status_col = None
        dynamic_statuses = []
        for sc in [
            "Pre Approval Status",
            "Request Status",
            "Perbaikan Assets Status",
        ]:
          if sc in df_claim.columns:
            dynamic_statuses.extend(df_claim[sc].dropna().unique().tolist())
        dynamic_statuses = sorted(list(set([str(x) for x in dynamic_statuses])))

      with col_f2:
        selected_sub_status = st.selectbox(
            "2️⃣ Pilih Status Rinci:", ["Semua Status Rinci"] + dynamic_statuses
        )
      with col_f3:
        search_ticket = st.text_input(
            "3️⃣ Cari No Tiket / Site ID / Cert#:",
            placeholder="Ketik Site ID / Cert#...",
        )

      df_filtered_drill = df_claim.copy()
      if selected_phase != "Semua Phase":
        df_filtered_drill = df_filtered_drill[
            df_filtered_drill[phase_col] == selected_phase
        ]

      if selected_sub_status != "Semua Status Rinci":
        if target_status_col and target_status_col in df_filtered_drill.columns:
          df_filtered_drill = df_filtered_drill[
              df_filtered_drill[target_status_col]
              .astype(str)
              .str.strip()
              .str.lower()
              .str.contains(selected_sub_status.lower(), na=False)
          ]

      if search_ticket:
        mask_search = False
        for col in df_filtered_drill.columns:
          mask_search = mask_search | df_filtered_drill[col].astype(
              str
          ).str.contains(search_ticket, case=False, na=False)
        df_filtered_drill = df_filtered_drill[mask_search]

      st.info(f"Menampilkan **{len(df_filtered_drill)}** baris data.")
      st.dataframe(df_filtered_drill, use_container_width=True)

      # --- EXPORT DATA KE EXCEL ---
      output_excel = io.BytesIO()
      with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
        df_filtered_drill.to_excel(
            writer, index=False, sheet_name="Filtered_Data"
        )
      excel_data = output_excel.getvalue()

      st.download_button(
          label="📥 Export Data Terfilter (Excel)",
          data=excel_data,
          file_name=f"Data_Garansi_Filtered_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          help="Klik untuk men-download hasil filter data di atas ke format Excel",
      )

    else:
      st.warning("Sheet 'Claim' kosong atau tidak ditemukan.")

  # =========================================================================
  # --- TAB 2: DASHBOARD PENGIRIMAN & AGING ---
  # =========================================================================
  with tab2:
    st.subheader(
        "🚚 Dashboard Pengiriman Barang MSS & KSO (Sheet Manual & Analytics)"
    )

    if not df_manual.empty:
      df_manual_calc = df_manual.copy()

      exact_columns = [
          "Pre Approval Cert#",
          "Site Id",
          "Sitename",
          "Provinsi",
          "Kota/Kab",
          "Material",
          "Quantity",
          "Current Phase",
          "Pre Approval Status",
          "Request Status",
          "Perbaikan Assets Status",
          "MSS Need Send?",
          "KSO Need Send?",
          "Date Pengiriman MSS",
          "Status Pengiriman MSS",
          "Resi Pengiriman",
          "Date Pengiriman KSO",
          "Status Pengiriman KSO / On hand MSS",
          "Remarks Proses Pengiriman",
      ]

      def get_col_ci(df, candidates):
        col_map = {str(c).lower().strip(): c for c in df.columns}
        for cand in candidates:
          key = cand.lower().strip()
          if key in col_map:
            return col_map[key]
        return None

      qty_col_manual = get_col_ci(df_manual_calc, ["Quantity", "Qty", "Jumlah"])
      if qty_col_manual:
        df_manual_calc["_qty_num"] = pd.to_numeric(
            df_manual_calc[qty_col_manual], errors="coerce"
        ).fillna(0)
      else:
        df_manual_calc["_qty_num"] = 1

      pbp_status_col_manual = get_col_ci(
          df_manual_calc, ["Perbaikan Assets Status", "Perbaikan Asset Status"]
      )
      status_cols_reject = [
          c
          for c in [
              get_col_ci(df_manual_calc, ["Pre Approval Status"]),
              get_col_ci(df_manual_calc, ["Request Status"]),
              pbp_status_col_manual,
              get_col_ci(df_manual_calc, ["Overall Status"]),
          ]
          if c is not None
      ]

      # --- METRIK SCOREBOARD ---
      df_mss_need = df_manual_calc[
          df_manual_calc["Status Pengiriman MSS"]
          .astype(str)
          .str.strip()
          .eq("MSS Need Send")
      ].copy()
      mss_need_send_cnt = len(df_mss_need)
      max_aging_mss_need = (
          df_mss_need["Aging_Created_Days"].max()
          if not df_mss_need.empty
          else 0
      )
      if pd.isna(max_aging_mss_need):
        max_aging_mss_need = 0

      mss_status_series = (
          df_manual_calc["Status Pengiriman MSS"].astype(str).str.strip()
          if "Status Pengiriman MSS" in df_manual_calc.columns
          else pd.Series("", index=df_manual_calc.index)
      )
      mask_mss_done = mss_status_series.eq("MSS Done Send") | (
          df_manual_calc["Date_MSS_dt"].notnull()
          if "Date_MSS_dt" in df_manual_calc.columns
          else False
      )

      df_mss_done = df_manual_calc[mask_mss_done].copy()
      mss_done_send_cnt = len(df_mss_done)
      qty_mss_to_kso = int(df_mss_done["_qty_num"].sum())
      max_aging_mss_done = (
          df_mss_done["Aging_MSS_Days"].max() if not df_mss_done.empty else 0
      )
      if pd.isna(max_aging_mss_done):
        max_aging_mss_done = 0

      df_kso_done = df_manual_calc[
          df_manual_calc["Date_KSO_dt"].notnull()
      ].copy()
      total_kso_done = len(df_kso_done)

      if status_cols_reject:
        mask_rejected = pd.Series(False, index=df_manual_calc.index)
        for sc in status_cols_reject:
          mask_rejected = mask_rejected | (
              df_manual_calc[sc]
              .astype(str)
              .str.contains("reject", case=False, na=False)
          )
      else:
        mask_rejected = pd.Series(False, index=df_manual_calc.index)

      df_mss_sent_rejected = df_manual_calc[mask_mss_done & mask_rejected].copy()
      mss_sent_rejected_cnt = len(df_mss_sent_rejected)
      qty_mss_sent_rejected = int(df_mss_sent_rejected["_qty_num"].sum())

      # --- METRIK SCOREBOARD (5 KOLOM, MSS DONE SEND PALING KIRI) ---
      mc1, mc2, mc3, mc4, mc5 = st.columns(5)
      with mc1:
        st.metric(
            label="✅ MSS Done Send",
            value=int(mss_done_send_cnt),
            delta=(
                f"Max Aging: {int(max_aging_mss_done)} Hari"
                if max_aging_mss_done > 0
                else "0 Hari"
            ),
            delta_color="inverse",
            help="Total tiket/item berstatus MSS Done Send beserta Max Aging",
        )
      with mc2:
        st.metric(
            label="🚨 MSS Need Send",
            value=int(mss_need_send_cnt),
            delta=(
                f"Max Aging: {int(max_aging_mss_need)} Hari"
                if max_aging_mss_need > 0
                else "0 Hari"
            ),
            delta_color="inverse",
        )
      with mc3:
        st.metric(
            label="📦 Qty MSS -> KSO",
            value=qty_mss_to_kso,
        )
      with mc4:
        st.metric(
            label="🏢 KSO Done Send",
            value=int(total_kso_done),
        )
      with mc5:
        st.metric(
            label="❌ MSS Sent & Rejected",
            value=mss_sent_rejected_cnt,
            delta=f"Qty: {qty_mss_sent_rejected}",
            delta_color="inverse",
            help="Sudah dikirim MSS namun status approval terkena Reject",
        )

      # --- BREAKDOWN ORG-CHART REMARKS PROSES PENGIRIMAN ---
      remarks_col = get_col_ci(
          df_manual_calc,
          [
              "Remarks Proses Pengiriman",
              "Remark Proses Pengiriman",
              "Remarks Pengiriman MSS",
          ],
      )
      if remarks_col:
        rem_lower = (
            df_manual_calc[remarks_col].fillna("").astype(str).str.strip().str.lower()
        )
        mask_kso_to_reg = rem_lower.str.contains(
            r"kso\s*to\s*wh\s*regional\s*mss", regex=True, na=False
        )
        mask_reg_to_jkt = mask_mss_done & rem_lower.str.contains(
            r"wh\s*regional\s*mss\s*to\s*wh\s*mss\s*jkt", regex=True, na=False
        )
        mask_reg_to_kso = mask_mss_done & rem_lower.str.contains(
            r"wh\s*regional\s*mss\s*to\s*kso", regex=True, na=False
        )
        mask_kso_done_reg = (
            df_manual_calc["Date_KSO_dt"].notnull() & mask_kso_to_reg
        )
        kso_reg_mask_use = (
            mask_kso_done_reg if mask_kso_done_reg.sum() > 0 else mask_kso_to_reg
        )
        kso_reg_cnt = int(kso_reg_mask_use.sum())
        kso_reg_qty = int(df_manual_calc.loc[kso_reg_mask_use, "_qty_num"].sum())
      else:
        mask_reg_to_jkt = pd.Series(False, index=df_manual_calc.index)
        mask_reg_to_kso = pd.Series(False, index=df_manual_calc.index)
        kso_reg_cnt, kso_reg_qty = 0, 0

      reg_jkt_cnt = int(mask_reg_to_jkt.sum())
      reg_jkt_qty = int(df_manual_calc.loc[mask_reg_to_jkt, "_qty_num"].sum())
      reg_kso_cnt = int(mask_reg_to_kso.sum())
      reg_kso_qty = int(df_manual_calc.loc[mask_reg_to_kso, "_qty_num"].sum())

      org_html = f"""
      <div class="org-wrap">
        <div class="org-grid">
          <div class="org-branch">
            <div class="org-drop"></div>
            <div class="org-children-wrap two">
              <div class="org-child">
                <div class="org-node">
                  <div class="org-node-title">WH Regional MSS → WH MSS JKT</div>
                  <div class="org-node-val">{reg_jkt_cnt}</div>
                  <div class="org-node-sub">Qty: {reg_jkt_qty} (MSS Done)</div>
                </div>
              </div>
              <div class="org-child">
                <div class="org-node">
                  <div class="org-node-title">WH Regional MSS → KSO</div>
                  <div class="org-node-val">{reg_kso_cnt}</div>
                  <div class="org-node-sub">Qty: {reg_kso_qty} (MSS Done)</div>
                </div>
              </div>
            </div>
          </div>
          <div></div>
          <div></div>
          <div class="org-branch">
            <div class="org-drop"></div>
            <div class="org-node">
              <div class="org-node-title">KSO to WH Regional MSS</div>
              <div class="org-node-val">{kso_reg_cnt}</div>
              <div class="org-node-sub">Qty: {kso_reg_qty} (KSO Done)</div>
            </div>
          </div>
          <div></div>
        </div>
      </div>
      """
      st.markdown(org_html, unsafe_allow_html=True)

      st.divider()

      # --- DOUGHNUT CHART STATUS SCOREBOARD + BAR CHART MATERIAL (SEJAJAR) ---
      st.markdown("### 📊 Ringkasan Status Pengiriman & Material Terkirim")
      col_v1, col_v2 = st.columns([1, 1.65], gap="large")

      with col_v1:
        df_status_donut = pd.DataFrame({
            "Status": [
                "MSS Done Send",
                "MSS Need Send",
                "KSO Done Send",
                "Reject",
            ],
            "Jumlah": [
                int(mss_done_send_cnt),
                int(mss_need_send_cnt),
                int(total_kso_done),
                int(mss_sent_rejected_cnt),
            ],
        })
        donut_colors = {
            "MSS Done Send": "#E15759",
            "MSS Need Send": "#4E79A7",
            "KSO Done Send": "#59A14F",
            "Reject": "#F28E2B",
        }

        fig_donut = px.pie(
            df_status_donut,
            names="Status",
            values="Jumlah",
            hole=0.58,
            color="Status",
            color_discrete_map=donut_colors,
            category_orders={
                "Status": [
                    "MSS Done Send",
                    "MSS Need Send",
                    "KSO Done Send",
                    "Reject",
                ]
            },
            title="<b>Proporsi Status Scoreboard</b>",
        )
        fig_donut.update_traces(
            textinfo="value+percent",
            textposition="inside",
            insidetextorientation="horizontal",
            marker=dict(line=dict(color="#FFFFFF", width=2)),
            hovertemplate=(
                "<b>%{label}</b><br>Jumlah: %{value}<br>Persentase:"
                " %{percent}<extra></extra>"
            ),
        )
        fig_donut.update_layout(
            template="plotly_white",
            paper_bgcolor="white",
            plot_bgcolor="white",
            showlegend=True,
            legend=dict(
                orientation="h",
                yanchor="top",
                y=-0.12,
                xanchor="center",
                x=0.5,
            ),
            margin=dict(t=45, b=70, l=15, r=15),
            height=430,
        )
        st.plotly_chart(
            fig_donut,
            use_container_width=True,
            key="donut_status_scoreboard_v2",
        )

      with col_v2:
        if not df_mss_done.empty and "Material" in df_mss_done.columns:
          df_mat_sent = (
              df_mss_done.assign(
                  Material_Norm=(
                      df_mss_done["Material"]
                      .astype(str)
                      .str.strip()
                      .str.upper()
                  )
              )
              .groupby("Material_Norm", as_index=False)
              .agg(
                  Total_Qty=("_qty_num", "sum"),
                  Jumlah_Item=("Material", "count"),
              )
              .rename(columns={"Material_Norm": "Material"})
              .sort_values("Total_Qty", ascending=False)
          )

          max_qty_mat = (
              float(df_mat_sent["Total_Qty"].max())
              if not df_mat_sent.empty
              else 1.0
          )

          fig_mat_kso = px.bar(
              df_mat_sent,
              x="Total_Qty",
              y="Material",
              orientation="h",
              text="Total_Qty",
              hover_data=["Jumlah_Item"],
              title="<b>Total Qty Material Terkirim (MSS -> KSO)</b>",
              color="Total_Qty",
              color_continuous_scale="Tealgrn",
          )
          fig_mat_kso.update_traces(
              textposition="outside",
              cliponaxis=False,
          )
          fig_mat_kso.update_layout(
              template="plotly_white",
              paper_bgcolor="white",
              plot_bgcolor="white",
              coloraxis_showscale=False,
              yaxis=dict(autorange="reversed", title=None),
              xaxis=dict(
                  title="Total Qty",
                  range=[0, max_qty_mat * 1.15],
                  showgrid=True,
                  gridcolor="#ECEFF1",
              ),
              margin=dict(t=45, b=35, l=10, r=45),
              height=max(390, 32 * len(df_mat_sent)),
          )
          st.plotly_chart(
              fig_mat_kso,
              use_container_width=True,
              key="chart_mat_mss_kso_v2",
          )
        else:
          st.info("Belum ada data material terkirim MSS ke KSO untuk dibuatkan chart.")

      if not df_mss_done.empty and "Material" in df_mss_done.columns:
        with st.expander("📋 Rincian Material Terkirim (MSS -> KSO)"):
          st.dataframe(df_mat_sent, use_container_width=True, hide_index=True)

      if not df_mss_sent_rejected.empty:
        with st.expander(
            f"⚠️ Detail Item Sudah Dikirim MSS tapi di-Reject ({mss_sent_rejected_cnt})"
        ):
          cols_rej = [
              c
              for c in exact_columns + status_cols_reject
              if c in df_mss_sent_rejected.columns
          ]
          st.dataframe(
              df_mss_sent_rejected[list(dict.fromkeys(cols_rej))],
              use_container_width=True,
              hide_index=True,
          )

      st.divider()

      # --- PETA SEBARAN LOKASI ---
      if (
          "latitude" in df_manual_calc.columns
          and "longitude" in df_manual_calc.columns
      ):
        df_map = df_manual_calc.dropna(
            subset=["latitude", "longitude"]
        ).copy()
        if not df_map.empty:
          st.markdown(
              "### 🗺️ OpenStreetMap / GIS Sebaran Lokasi Site Pengiriman"
          )
          st.pydeck_chart(
              pdk.Deck(
                  map_style="mapbox://styles/mapbox/light-v10",
                  initial_view_state=pdk.ViewState(
                      latitude=df_map["latitude"].mean(),
                      longitude=df_map["longitude"].mean(),
                      zoom=4,
                      pitch=0,
                  ),
                  layers=[
                      pdk.Layer(
                          "ScatterplotLayer",
                          data=df_map,
                          get_position="[longitude, latitude]",
                          get_color="[37, 99, 235, 180]",
                          get_radius=20000,
                          pickable=True,
                      ),
                  ],
                  tooltip={
                      "html": (
                          "<b>Site ID:</b> {Site Id}<br/><b>Sitename:</b>"
                          " {Sitename}<br/><b>Provinsi:</b> {Provinsi}"
                      ),
                      "style": {
                          "color": "white",
                          "backgroundColor": "#1E293B",
                      },
                  },
              ),
              key="map_pengiriman_manual_v1",
          )
          st.divider()

      def get_unique_valid_cols(df, base_cols, aging_col_name):
        available = [c for c in base_cols if c in df.columns]
        if aging_col_name in df.columns and aging_col_name not in available:
          available.append(aging_col_name)
        return list(dict.fromkeys(available))

      st.markdown("### 📦 Detail Tabel Pengiriman MSS & Status Approval")

      df_mss_summary = df_manual_calc[
          df_manual_calc["Status Pengiriman MSS"]
          .astype(str)
          .str.strip()
          .isin(["MSS Need Send", "MSS Done Send"])
      ].copy()

      if not df_mss_summary.empty:
        df_mss_summary["Aging Days"] = np.where(
            df_mss_summary["Status Pengiriman MSS"].str.strip()
            == "MSS Need Send",
            df_mss_summary["Aging_Created_Days"],
            df_mss_summary["Aging_MSS_Days"],
        )
        df_mss_summary["Aging Days"] = (
            df_mss_summary["Aging Days"].fillna(0).astype(int)
        )

        available_mss_statuses = (
            df_mss_summary["Status Pengiriman MSS"]
            .astype(str)
            .str.strip()
            .unique()
            .tolist()
        )
        selected_mss_status = st.selectbox(
            "🔍 Filter Status Pengiriman MSS:",
            options=["Semua Status"] + available_mss_statuses,
            index=0,
            key="filter_status_mss_v1",
        )

        if selected_mss_status != "Semua Status":
          df_mss_filtered = df_mss_summary[
              df_mss_summary["Status Pengiriman MSS"].str.strip()
              == selected_mss_status
          ]
        else:
          df_mss_filtered = df_mss_summary.copy()

        df_mss_summary_sorted = df_mss_filtered.sort_values(
            by=["Status Pengiriman MSS", "Aging Days"], ascending=[False, False]
        )

        cols_mss = get_unique_valid_cols(
            df_mss_summary_sorted, exact_columns, "Aging Days"
        )
        df_display_mss = df_mss_summary_sorted[cols_mss].copy()

        def highlight_aging(val):
          try:
            val_int = int(val)
            if val_int > 30:
              return (
                  "background-color: #FFC7CE; color: #9C0006; font-weight: bold"
              )
            elif 15 <= val_int <= 30:
              return "background-color: #FFEB9C; color: #9C6500;"
            else:
              return "background-color: #C6EFCE; color: #006100;"
          except Exception:
            return ""

        styled_mss_df = df_display_mss.style.map(
            highlight_aging,
            subset=(
                ["Aging Days"] if "Aging Days" in df_display_mss.columns else []
            ),
        ).format({"Aging Days": "{:.0f}"})

        st.dataframe(styled_mss_df, use_container_width=True, hide_index=True)
      else:
        st.info("Tidak ada data pengiriman MSS.")

      st.divider()

      st.markdown("### 🚛 Detail Pengiriman KSO ke MSS (Barang Pengganti)")
      if not df_kso_done.empty:
        df_kso_display = df_kso_done.copy()
        aging_kso_src = (
            df_kso_display["Aging_KSO_Days"]
            if "Aging_KSO_Days" in df_kso_display.columns
            else df_kso_display.get("Aging_Created_Days", 0)
        )
        df_kso_display["Aging Days"] = (
            pd.to_numeric(aging_kso_src, errors="coerce").fillna(0).astype(int)
        )
        df_kso_display = df_kso_display.sort_values(
            by=["Aging Days"], ascending=False
        )

        cols_kso = get_unique_valid_cols(
            df_kso_display, exact_columns, "Aging Days"
        )
        styled_kso_df = (
            df_kso_display[cols_kso]
            .style.map(
                highlight_aging,
                subset=(
                    ["Aging Days"]
                    if "Aging Days" in df_kso_display[cols_kso].columns
                    else []
                ),
            )
            .format({"Aging Days": "{:.0f}"})
        )
        st.dataframe(styled_kso_df, use_container_width=True, hide_index=True)
      else:
        st.info("Belum ada barang pengganti yang dikirim oleh KSO.")

    else:
      st.warning("Sheet 'Manual' kosong atau tidak ditemukan.")

  # =========================================================================
  # --- TAB 3: EXECUTIVE SUMMARY ---
  # =========================================================================
  with tab3:
    st.subheader("📈 Executive Summary & Logistik Performance")
    st.markdown(
        "Ringkasan fokus operasional pengiriman vendor MSS & KSO untuk"
        " manajemen."
    )

    if not df_manual.empty:
      total_manual = len(df_manual)
      mss_need_cnt = (
          df_manual["Status Pengiriman MSS"]
          .astype(str)
          .str.strip()
          .eq("MSS Need Send")
          .sum()
      )
      mss_done_cnt = (
          df_manual["Status Pengiriman MSS"]
          .astype(str)
          .str.strip()
          .eq("MSS Done Send")
          .sum()
      )
      kso_done_cnt = df_manual["Date_KSO_dt"].notnull().sum()

      ex1, ex2, ex3, ex4 = st.columns(4)
      ex1.metric("📦 Total Item Dimonitor", f"{total_manual} Item")
      ex2.metric(
          "🚨 MSS Need Send (Pending)",
          f"{mss_need_cnt} Item",
          help="Material yang masih menunggu dikirim oleh MSS",
      )
      ex3.metric("✅ MSS Done Send", f"{mss_done_cnt} Item")
      ex4.metric("🏢 KSO Done Send", f"{kso_done_cnt} Item")

      st.divider()

      col_e1, col_e2 = st.columns(2)

      with col_e1:
        st.markdown("##### 📊 Proporsi Status Pengiriman MSS")
        mss_status_counts = (
            df_manual["Status Pengiriman MSS"].value_counts().reset_index()
        )
        mss_status_counts.columns = ["Status MSS", "Jumlah"]

        fig_pie_mss = px.pie(
            mss_status_counts,
            names="Status MSS",
            values="Jumlah",
            hole=0.4,
            color_discrete_sequence=px.colors.qualitative.Safe,
        )
        fig_pie_mss.update_traces(textinfo="percent+label")
        fig_pie_mss.update_layout(margin=dict(t=20, b=20, l=10, r=10), height=380)
        st.plotly_chart(fig_pie_mss, use_container_width=True)

      with col_e2:
        st.markdown("##### 🏗️ Top 5 Material dengan Aktivitas Terbanyak")
        if "Material" in df_manual.columns:
          mat_top = df_manual["Material"].value_counts().head(5).reset_index()
          mat_top.columns = ["Material", "Jumlah"]

          fig_mat_bar = px.bar(
              mat_top,
              x="Jumlah",
              y="Material",
              orientation="h",
              text="Jumlah",
              color="Jumlah",
              color_continuous_scale="Blues",
          )
          fig_mat_bar.update_traces(textposition="outside")
          fig_mat_bar.update_layout(
              yaxis=dict(autorange="reversed"),
              margin=dict(t=20, b=20, l=10, r=10),
              height=380,
          )
          st.plotly_chart(fig_mat_bar, use_container_width=True)
        else:
          st.info("Data material tidak tersedia.")

    else:
      st.warning("Sheet 'Manual' kosong.")

else:
  st.error(
      f"⚠️ File Excel `{EXCEL_FILE_PATH}` tidak ditemukan!"
      " Pastikan file `Garansi_AMS.xlsx` sudah di-upload ke folder repository"
      " GitHub."
  )
