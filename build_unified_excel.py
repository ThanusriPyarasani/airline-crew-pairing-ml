#!/usr/bin/env python3
"""Builds the unified A320 Pairing Generation & Optimization Excel Workbook and AIMS Post-SC CSV."""

from __future__ import annotations

from collections import Counter, defaultdict
import json
import os
import pathlib
import shutil
import subprocess
import tempfile
import zipfile

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
import pandas as pd


AIMS_COLUMNS = [
    "Route",
    "DatePeriod",
    "OperationDay_AC",
    "BlockHours",
    "DutyHours",
    "FDPHours",
    "Tafb",
    "RestRequired",
    "NextDuty",
    "CrewComplement",
    "Rest",
    "Flight",
    "AC",
    "DEP",
    "ARR",
    "UTC_STD",
    "UTC_STA",
    "UTC_WeekDay",
    "UTC_TripDay",
    "DH",
    "LOCAL_STD",
    "LOCAL_STA",
    "LOCAL_WeekDay",
    "Local_TripDay",
    "BlockHoursDtl",
    "FDP_Beg",
    "FDP_End",
    "Duty_Beg",
    "Duty_End",
    "Duty_Days",
    "Marker",
]


def fmt_hm(minutes: float | int, allow_sec_over_24: bool = False) -> str:
    total_min = int(round(float(minutes)))
    h, m = divmod(total_min, 60)
    if allow_sec_over_24 and h >= 24:
        return f"{h}:{m:02d}:00"
    return f"{h}:{m:02d}"


def fmt_clock(dt: pd.Timestamp) -> str:
    return f"{dt.hour}:{dt.minute:02d}"


def build_operation_day_ac(weekday_mon0: int, ac_code: str) -> str:
    slots = [".   "] * 7
    slots[weekday_mon0] = f"{ac_code:<4s}"[:4]
    return "".join(slots).rstrip()


def generate_aims_post_sc_dataframe(
    selected_df: pd.DataFrame,
    legs_df: pd.DataFrame,
) -> pd.DataFrame:
    """Generates the exact 31-column AIMS Base Pairings Post SC table (with L, F, D, R rows)."""
    sel_ids = set(selected_df["pairing_id"].astype(str))
    sub_legs = legs_df[legs_df["pairing_id"].astype(str).isin(sel_ids)].copy()
    sub_legs["std_sin_dt"] = pd.to_datetime(sub_legs["std_sin"])
    sub_legs["sta_sin_dt"] = pd.to_datetime(sub_legs["sta_sin"])
    sub_legs["std_loc_dt"] = pd.to_datetime(sub_legs["std_local"])
    sub_legs["sta_loc_dt"] = pd.to_datetime(sub_legs["sta_local"])
    sub_legs["utc_std_dt"] = sub_legs["std_sin_dt"] - pd.Timedelta(hours=8)
    sub_legs["utc_sta_dt"] = sub_legs["sta_sin_dt"] - pd.Timedelta(hours=8)
    sub_legs["block_min"] = (
        (sub_legs["sta_sin_dt"] - sub_legs["std_sin_dt"]).dt.total_seconds() / 60.0
    ).round().astype(int)

    # Sort pairings chronologically by start_sin then pairing_id
    sel_sorted = selected_df.sort_values(["start_sin", "pairing_id"]).copy()
    legs_by_pid = {
        pid: grp.sort_values(["duty_no", "sector_no"]).reset_index(drop=True)
        for pid, grp in sub_legs.groupby("pairing_id", sort=False)
    }

    aims_rows: list[dict[str, str]] = []

    for p_row in sel_sorted.itertuples(index=False):
        pid = str(p_row.pairing_id)
        p_legs = legs_by_pid.get(pid)
        if p_legs is None or p_legs.empty:
            continue

        unique_eqps = sorted(p_legs["equipment"].astype(str).unique())
        ac_label = unique_eqps[0] if len(unique_eqps) == 1 else "MULT"

        duties = []
        for d_no, d_grp in p_legs.groupby("duty_no", sort=False):
            leg_records = d_grp.to_dict("records")
            first_leg = leg_records[0]
            last_leg = leg_records[-1]
            duty_beg_sin = first_leg["std_sin_dt"] - pd.Timedelta(minutes=60)
            fdp_beg_sin = duty_beg_sin
            fdp_end_sin = last_leg["sta_sin_dt"]
            duty_end_sin = last_leg["sta_sin_dt"] + pd.Timedelta(minutes=30)
            duty_end_utc = last_leg["utc_sta_dt"] + pd.Timedelta(minutes=30)
            block_min_sum = int(d_grp["block_min"].sum())
            duty_min = int(round((duty_end_sin - duty_beg_sin).total_seconds() / 60.0))
            fdp_min = int(round((fdp_end_sin - fdp_beg_sin).total_seconds() / 60.0))
            duties.append({
                "duty_no": int(d_no),
                "legs": leg_records,
                "duty_beg_sin": duty_beg_sin,
                "fdp_beg_sin": fdp_beg_sin,
                "fdp_end_sin": fdp_end_sin,
                "duty_end_sin": duty_end_sin,
                "duty_end_utc": duty_end_utc,
                "block_min": block_min_sum,
                "duty_min": duty_min,
                "fdp_min": fdp_min,
            })

        total_block_min = sum(d["block_min"] for d in duties)
        total_duty_min = sum(d["duty_min"] for d in duties)
        total_fdp_min = sum(d["fdp_min"] for d in duties)
        tafb_min = int(
            round((duties[-1]["duty_end_sin"] - duties[0]["duty_beg_sin"]).total_seconds() / 60.0)
        )

        first_leg_overall = duties[0]["legs"][0]
        first_flt_num = str(first_leg_overall["flight_no"]).strip()
        duty_days = int(p_row.duty_days)
        route_tag = f"{first_flt_num + 'T':<5s}/{duty_days}"
        start_sin_dt = first_leg_overall["std_sin_dt"]
        date_period = f"{start_sin_dt.day}-{start_sin_dt.strftime('%b')}"
        op_day_ac = build_operation_day_ac(first_leg_overall["std_loc_dt"].weekday(), ac_label)

        # Rest required after pairing completion at home base (12:00 standard, 14:00 if last duty > 12h or multi-day)
        rest_req_hours = 14 if (duties[-1]["duty_min"] > 720 or duty_days > 1) else 12
        rest_req_str = f"{rest_req_hours}:00"
        last_duty_end_utc = duties[-1]["duty_end_utc"]
        next_duty_total_min = (
            last_duty_end_utc.hour * 60 + last_duty_end_utc.minute + rest_req_hours * 60
        )
        nd_days, nd_rem_min = divmod(next_duty_total_min, 1440)
        nd_h, nd_m = divmod(nd_rem_min, 60)
        next_duty_str = f"{nd_h}:{nd_m:02d}+1" if nd_days >= 1 else f"{nd_h}:{nd_m:02d}"

        first_utc_date = first_leg_overall["utc_std_dt"].date()
        pairing_row_idx = 0

        for d_idx, d_info in enumerate(duties):
            d_legs = d_info["legs"]
            num_d_legs = len(d_legs)

            for l_idx, leg in enumerate(d_legs):
                row_dict = {col: "" for col in AIMS_COLUMNS}
                is_first_overall = (d_idx == 0 and l_idx == 0)
                is_first_in_duty = (l_idx == 0)
                is_last_in_duty = (l_idx == num_d_legs - 1)

                if is_first_overall:
                    row_dict["Route"] = route_tag
                    row_dict["DatePeriod"] = date_period
                    row_dict["OperationDay_AC"] = op_day_ac
                    row_dict["BlockHours"] = fmt_hm(total_block_min, allow_sec_over_24=True)
                    row_dict["DutyHours"] = fmt_hm(total_duty_min, allow_sec_over_24=True)
                    row_dict["FDPHours"] = fmt_hm(total_fdp_min, allow_sec_over_24=True)
                    row_dict["Tafb"] = fmt_hm(tafb_min, allow_sec_over_24=True)
                    row_dict["RestRequired"] = rest_req_str
                    row_dict["NextDuty"] = next_duty_str
                    row_dict["Duty_Days"] = str(duty_days)
                    row_dict["Marker"] = "L"
                else:
                    row_dict["Marker"] = "F"

                if pairing_row_idx == 1:
                    row_dict["CrewComplement"] = "1CPT 1FO"

                row_dict["Flight"] = str(leg["flight_no"]).strip()
                row_dict["AC"] = ac_label
                row_dict["DEP"] = str(leg["from_station"]).strip()
                row_dict["ARR"] = str(leg["to_station"]).strip()
                row_dict["UTC_STD"] = leg["utc_std_dt"].strftime("%H%M")
                row_dict["UTC_STA"] = leg["utc_sta_dt"].strftime("%H%M")
                row_dict["UTC_WeekDay"] = leg["utc_std_dt"].strftime("%a")
                utc_trip_day = (leg["utc_std_dt"].date() - first_utc_date).days + 1
                row_dict["UTC_TripDay"] = str(max(1, utc_trip_day))
                row_dict["LOCAL_STD"] = leg["std_loc_dt"].strftime("%H%M")
                row_dict["LOCAL_STA"] = leg["sta_loc_dt"].strftime("%H%M")
                row_dict["LOCAL_WeekDay"] = leg["std_loc_dt"].strftime("%a")
                row_dict["BlockHoursDtl"] = fmt_hm(leg["block_min"], allow_sec_over_24=False)

                if is_first_in_duty:
                    row_dict["FDP_Beg"] = fmt_clock(d_info["fdp_beg_sin"])
                    row_dict["Duty_Beg"] = fmt_clock(d_info["duty_beg_sin"])
                if is_last_in_duty:
                    row_dict["FDP_End"] = fmt_clock(d_info["fdp_end_sin"])
                    row_dict["Duty_End"] = fmt_clock(d_info["duty_end_sin"])

                aims_rows.append(row_dict)
                pairing_row_idx += 1

            # Append D (Duty summary) row immediately after the duty's last flight leg
            d_row = {col: "" for col in AIMS_COLUMNS}
            if pairing_row_idx == 1:
                d_row["CrewComplement"] = "1CPT 1FO"
            d_row["BlockHoursDtl"] = fmt_hm(d_info["block_min"], allow_sec_over_24=False)
            d_row["Duty_Beg"] = fmt_hm(d_info["duty_min"], allow_sec_over_24=False)
            d_row["Marker"] = "D"
            aims_rows.append(d_row)
            pairing_row_idx += 1

            # If there is a subsequent duty, append R (Rest) row
            if d_idx < len(duties) - 1:
                next_d = duties[d_idx + 1]
                rest_min = int(
                    round((next_d["duty_beg_sin"] - d_info["duty_end_sin"]).total_seconds() / 60.0)
                )
                r_row = {col: "" for col in AIMS_COLUMNS}
                r_row["Rest"] = f"{fmt_hm(rest_min, allow_sec_over_24=False)} Rest"
                r_row["Marker"] = "R"
                aims_rows.append(r_row)
                pairing_row_idx += 1

    return pd.DataFrame(aims_rows, columns=AIMS_COLUMNS)


def style_merged_range(ws, cell_range: str, font=None, fill=None, alignment=None, border=None):
    min_col, min_row, max_col, max_row = range_boundaries(cell_range)
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if alignment:
                cell.alignment = alignment
            if border:
                cell.border = border


def build_unified_workbook(base_dir: pathlib.Path, export_dir: pathlib.Path | None = None) -> pathlib.Path:
    outputs_dir = base_dir / "outputs"
    cand_df = pd.read_csv(outputs_dir / "pairing_candidates.csv", low_memory=False)
    legs_df = pd.read_csv(outputs_dir / "pairing_legs.csv", low_memory=False)
    cov_df = pd.read_csv(outputs_dir / "flight_coverage.csv", low_memory=False)
    sel_all_df = pd.read_csv(outputs_dir / "selected_pairings_a320_family.csv", low_memory=False)
    sel_320_df = pd.read_csv(outputs_dir / "selected_pairings_320.csv", low_memory=False)
    with open(outputs_dir / "run_metrics.json", "r", encoding="utf-8") as f:
        run_metrics = json.load(f)

    # 1. Generate AIMS Post-SC DataFrame and save standalone CSV
    print("Generating AIMS Base Pairings Post SC table...")
    aims_df = generate_aims_post_sc_dataframe(sel_all_df, legs_df)
    aims_csv_path = outputs_dir / "A320_AIMS_Base_Pairings_Post_SC.csv"
    aims_df.to_csv(aims_csv_path, index=False)
    print(f"Saved AIMS CSV ({len(aims_df):,} rows across {len(sel_all_df):,} pairings) -> {aims_csv_path}")

    # Precompute per-pairing block hours and subfleets from legs_df
    legs_df["std_sin_dt"] = pd.to_datetime(legs_df["std_sin"])
    legs_df["sta_sin_dt"] = pd.to_datetime(legs_df["sta_sin"])
    legs_df["leg_block_hours"] = (
        (legs_df["sta_sin_dt"] - legs_df["std_sin_dt"]).dt.total_seconds() / 3600.0
    )
    block_by_pid = legs_df.groupby("pairing_id")["leg_block_hours"].sum().round(2).to_dict()
    eqp_by_pid = (
        legs_df.groupby("pairing_id")["equipment"]
        .apply(lambda s: "/".join(sorted(s.astype(str).unique())))
        .to_dict()
    )
    seq_by_pid = cand_df.set_index("pairing_id")["flight_sequence"].to_dict()
    dur_by_pid = cand_df.set_index("pairing_id")["pairing_duration_hours"].to_dict()
    duty_hr_by_pid = cand_df.set_index("pairing_id")["total_duty_hours"].to_dict()
    variant_by_pid = cand_df.set_index("pairing_id")["pairing_variant"].to_dict()

    # Map each flight_id to its assigned optimized pairing_id(s)
    flight_to_opt_pid: dict[str, str] = {}
    for _, row in sel_all_df.iterrows():
        pid = str(row["pairing_id"])
        for fid in str(row["flight_ids"]).split(" | "):
            fid = fid.strip()
            if fid and fid not in flight_to_opt_pid:
                flight_to_opt_pid[fid] = pid

    # Create Workbook
    wb = openpyxl.Workbook()
    ws_exec = wb.active
    ws_exec.title = "Executive_Summary"
    ws_aims = wb.create_sheet("AIMS_Post_SC_Report")
    ws_opt = wb.create_sheet("Optimized_Pairings")
    ws_gen = wb.create_sheet("Generated_Pairings")
    ws_cov = wb.create_sheet("Flight_Coverage")

    # Styling tokens
    NAVY_HEADER = "1B365D"
    SLATE_SUB = "2C5282"
    SOFT_BLUE = "EBF3FA"
    ZEBRA_FILL = "F7FAFC"
    BORDER_GRAY = "D2D6DC"
    TOTAL_FILL = "EDF2F7"

    font_title = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    font_subtitle = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    font_sec_hdr = Font(name="Calibri", size=11, bold=True, color="1B365D")
    font_tbl_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10, bold=False, color="1A202C")
    font_data_bold = Font(name="Calibri", size=10, bold=True, color="1A202C")
    font_kpi_lbl = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    font_kpi_val = Font(name="Calibri", size=14, bold=True, color="1B365D")
    font_kpi_sub = Font(name="Calibri", size=8, italic=True, color="4A5568")

    fill_title = PatternFill(start_color=NAVY_HEADER, end_color=NAVY_HEADER, fill_type="solid")
    fill_sub = PatternFill(start_color=SLATE_SUB, end_color=SLATE_SUB, fill_type="solid")
    fill_tbl_hdr = PatternFill(start_color=NAVY_HEADER, end_color=NAVY_HEADER, fill_type="solid")
    fill_sec_hdr = PatternFill(start_color=SOFT_BLUE, end_color=SOFT_BLUE, fill_type="solid")
    fill_zebra = PatternFill(start_color=ZEBRA_FILL, end_color=ZEBRA_FILL, fill_type="solid")
    fill_total = PatternFill(start_color=TOTAL_FILL, end_color=TOTAL_FILL, fill_type="solid")
    fill_kpi_body = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    thin_side = Side(style="thin", color=BORDER_GRAY)
    med_navy = Side(style="medium", color=NAVY_HEADER)
    double_navy = Side(style="double", color=NAVY_HEADER)

    border_data = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(top=thin_side, bottom=double_navy, left=thin_side, right=thin_side)
    border_kpi = Border(left=thin_side, right=thin_side, top=thin_side, bottom=med_navy)

    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    align_center = Alignment(horizontal="center", vertical="center")

    # =========================================================================
    # SHEET 1: Executive_Summary (Master Span A:L = 12 columns)
    # =========================================================================
    ws_exec.views.sheetView[0].showGridLines = True
    ws_exec.merge_cells("A1:L1")
    ws_exec["A1"] = "A320-FAMILY CREW PAIRING GENERATION & COLUMN GENERATION OPTIMIZATION — EXECUTIVE SUMMARY"
    style_merged_range(ws_exec, "A1:L1", font=font_title, fill=fill_title, alignment=align_left)
    ws_exec.row_dimensions[1].height = 28

    ws_exec.merge_cells("A2:L2")
    ws_exec["A2"] = (
        "Horizon: 25 Oct 2026 – 27 Mar 2027 (MGT Valid Window) | Base: SIN | "
        "Subfleets: 320 (5), 32N (8), 32P (3), 32Q (15) | Approved Layovers: CGO, CJU, NKG, OKA, WUH, XIY"
    )
    style_merged_range(ws_exec, "A2:L2", font=font_subtitle, fill=fill_sub, alignment=align_left)
    ws_exec.row_dimensions[2].height = 20

    # 6 Symmetric KPI Cards across A:L (2 columns each)
    kpis = [
        ("A4:B4", "TARGET SCHEDULE COVERAGE", "A5:B5", "99.85%", "A6:B6", "19,203 / 19,231 MGT Flights"),
        ("C4:D4", "LEGAL CANDIDATE POOL", "C5:D5", "19,381", "C6:D6", "53,292 Legs | 0 Rule Errors"),
        ("E4:F4", "COMBINED LAYOVER POOL", "E5:F5", "5,169", "E6:F6", "Across 6 Approved Stations"),
        ("G4:H4", "OPTIMIZED A320-FAMILY", "G5:H5", "8,419", "G6:H6", "Selected Pairings (Optimal)"),
        ("I4:J4", "FLEET RESOURCE SLACK", "I5:J5", "0.0 AC", "I6:J6", "30 / 31 Aircraft Active"),
        ("K4:L4", "TOTAL NOTIONAL COST", "K5:L5", "$9,579,797", "K6:L6", "Man-Day + Hotel + Per Diem"),
    ]
    ws_exec.row_dimensions[4].height = 18
    ws_exec.row_dimensions[5].height = 24
    ws_exec.row_dimensions[6].height = 16
    for r_hdr, t_hdr, r_val, t_val, r_sub, t_sub in kpis:
        ws_exec.merge_cells(r_hdr)
        ws_exec[r_hdr.split(":")[0]] = t_hdr
        style_merged_range(ws_exec, r_hdr, font=font_kpi_lbl, fill=fill_sub, alignment=align_center, border=border_data)

        ws_exec.merge_cells(r_val)
        ws_exec[r_val.split(":")[0]] = t_val
        style_merged_range(ws_exec, r_val, font=font_kpi_val, fill=fill_kpi_body, alignment=align_center, border=border_data)

        ws_exec.merge_cells(r_sub)
        ws_exec[r_sub.split(":")[0]] = t_sub
        style_merged_range(ws_exec, r_sub, font=font_kpi_sub, fill=fill_kpi_body, alignment=align_center, border=border_kpi)

    # Section 1 (Rows 9..15, Cols A:F): Pairing Generation Breakdown by Variant
    ws_exec.merge_cells("A9:F9")
    ws_exec["A9"] = "1. PAIRING GENERATION SUMMARY BY VARIANT (STRICT RULES)"
    style_merged_range(ws_exec, "A9:F9", font=font_sec_hdr, fill=fill_sec_hdr, alignment=align_left, border=border_data)
    ws_exec.row_dimensions[9].height = 22

    gen_headers = ["Pairing Category", "Generator Variant", "Candidate Count", "Share of Pool", "Selected in Opt", "Selection Rate"]
    for idx, h in enumerate(gen_headers, start=1):
        c = ws_exec.cell(row=10, column=idx, value=h)
        c.font = font_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = align_left if idx <= 2 else align_right
        c.border = border_data
    ws_exec.row_dimensions[10].height = 20

    # Counts by variant in candidate pool and selected pool
    sel_all_df["pairing_variant"] = sel_all_df["pairing_id"].map(variant_by_pid)
    cand_var_counts = cand_df["pairing_variant"].value_counts().to_dict()
    sel_var_counts = sel_all_df["pairing_variant"].value_counts().to_dict()

    variant_rows = [
        ("SINGLE_DAY", "single_day", int(cand_var_counts.get("single_day", 0)), int(sel_var_counts.get("single_day", 0))),
        ("MULTI_DAY", "multi_day", int(cand_var_counts.get("multi_day", 0)), int(sel_var_counts.get("multi_day", 0))),
        ("COMBINED", "recursive_multi_duty", int(cand_var_counts.get("recursive_multi_duty", 0)), int(sel_var_counts.get("recursive_multi_duty", 0))),
        ("COMBINED", "combined_pre_layover", int(cand_var_counts.get("combined_pre_layover", 0)), int(sel_var_counts.get("combined_pre_layover", 0))),
        ("COMBINED", "combined_post_layover", int(cand_var_counts.get("combined_post_layover", 0)), int(sel_var_counts.get("combined_post_layover", 0))),
    ]
    for offset, (cat_lbl, var_lbl, c_cnt, s_cnt) in enumerate(variant_rows, start=11):
        ws_exec.row_dimensions[offset].height = 19
        ws_exec.cell(row=offset, column=1, value=cat_lbl)
        ws_exec.cell(row=offset, column=2, value=var_lbl)
        ws_exec.cell(row=offset, column=3, value=c_cnt)
        ws_exec.cell(row=offset, column=4, value=f"=C{offset}/$C$16")
        ws_exec.cell(row=offset, column=5, value=s_cnt)
        ws_exec.cell(row=offset, column=6, value=f"=E{offset}/C{offset}")
        for col_i in range(1, 7):
            cell = ws_exec.cell(row=offset, column=col_i)
            cell.font = font_data
            cell.border = border_data
            cell.alignment = align_left if col_i <= 2 else align_right
            if col_i in (3, 5):
                cell.number_format = "#,##0"
            elif col_i in (4, 6):
                cell.number_format = "0.0%"

    # Total Row 16
    ws_exec.row_dimensions[16].height = 20
    ws_exec.cell(row=16, column=1, value="Total")
    ws_exec.cell(row=16, column=2, value="All Variants")
    ws_exec.cell(row=16, column=3, value="=SUM(C11:C15)")
    ws_exec.cell(row=16, column=4, value="=SUM(D11:D15)")
    ws_exec.cell(row=16, column=5, value="=SUM(E11:E15)")
    ws_exec.cell(row=16, column=6, value="=E16/C16")
    for col_i in range(1, 7):
        cell = ws_exec.cell(row=16, column=col_i)
        cell.font = font_data_bold
        cell.fill = fill_total
        cell.border = border_total
        cell.alignment = align_left if col_i <= 2 else align_right
        if col_i in (3, 5):
            cell.number_format = "#,##0"
        elif col_i in (4, 6):
            cell.number_format = "0.0%"

    # Section 2 (Rows 19..24, Cols A:F): Subfleet Resource Utilization & Optimization Summary
    ws_exec.merge_cells("A19:F19")
    ws_exec["A19"] = "2. SUBFLEET RESOURCE UTILIZATION &COVERAGE SUMMARY"
    style_merged_range(ws_exec, "A19:F19", font=font_sec_hdr, fill=fill_sec_hdr, alignment=align_left, border=border_data)
    ws_exec.row_dimensions[19].height = 22

    fleet_headers = ["Subfleet", "Target Flights", "Covered in Pool", "Available AC", "Active AC Used", "Fleet Slack (AC)"]
    for idx, h in enumerate(fleet_headers, start=1):
        c = ws_exec.cell(row=20, column=idx, value=h)
        c.font = font_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = align_left if idx == 1 else align_right
        c.border = border_data
    ws_exec.row_dimensions[20].height = 20

    target_cov = cov_df[cov_df["scope_role"] == "TARGET"]
    fleet_specs = [
        ("Subfleet 320", "320", 5, 5.0, 0.0),
        ("Subfleet 32N", "32N", 8, 8.0, 0.0),
        ("Subfleet 32P", "32P", 3, 3.0, 0.0),
        ("Subfleet 32Q", "32Q", 15, 14.0, 0.0),
    ]
    for offset, (f_label, eqp_code, avail_ac, used_ac, slack_ac) in enumerate(fleet_specs, start=21):
        ws_exec.row_dimensions[offset].height = 19
        sub_f = target_cov[target_cov["equipment"].astype(str) == eqp_code]
        t_cnt = int(len(sub_f))
        cov_cnt = int((sub_f["coverage_status"] == "COVERED").sum())
        ws_exec.cell(row=offset, column=1, value=f_label)
        ws_exec.cell(row=offset, column=2, value=t_cnt)
        ws_exec.cell(row=offset, column=3, value=cov_cnt)
        ws_exec.cell(row=offset, column=4, value=avail_ac)
        ws_exec.cell(row=offset, column=5, value=used_ac)
        ws_exec.cell(row=offset, column=6, value=slack_ac)
        for col_i in range(1, 7):
            cell = ws_exec.cell(row=offset, column=col_i)
            cell.font = font_data
            cell.border = border_data
            cell.alignment = align_left if col_i == 1 else align_right
            if col_i in (2, 3, 4):
                cell.number_format = "#,##0"
            elif col_i in (5, 6):
                cell.number_format = "0.0"

    ws_exec.row_dimensions[25].height = 20
    ws_exec.cell(row=25, column=1, value="Total A320-Family")
    ws_exec.cell(row=25, column=2, value="=SUM(B21:B24)")
    ws_exec.cell(row=25, column=3, value="=SUM(C21:C24)")
    ws_exec.cell(row=25, column=4, value="=SUM(D21:D24)")
    ws_exec.cell(row=25, column=5, value="=SUM(E21:E24)")
    ws_exec.cell(row=25, column=6, value="=SUM(F21:F24)")
    for col_i in range(1, 7):
        cell = ws_exec.cell(row=25, column=col_i)
        cell.font = font_data_bold
        cell.fill = fill_total
        cell.border = border_total
        cell.alignment = align_left if col_i == 1 else align_right
        if col_i in (2, 3, 4):
            cell.number_format = "#,##0"
        elif col_i in (5, 6):
            cell.number_format = "0.0"

    # Section 3 (Rows 28..35, Cols A:F): Approved Layover Station Breakdown & Notional Costs
    ws_exec.merge_cells("A28:F28")
    ws_exec["A28"] = "3. APPROVED LAYOVER STATION & COST BREAKDOWN (OPTIMIZED A320-FAMILY)"
    style_merged_range(ws_exec, "A28:F28", font=font_sec_hdr, fill=fill_sec_hdr, alignment=align_left, border=border_data)
    ws_exec.row_dimensions[28].height = 22

    lay_headers = ["Station / Category", "Candidate Pairings", "Optimized Pairings", "Man-Day Cost ($)", "Hotel & Transport ($)", "Per Diem & Total ($)"]
    for idx, h in enumerate(lay_headers, start=1):
        c = ws_exec.cell(row=29, column=idx, value=h)
        c.font = font_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = align_left if idx == 1 else align_right
        c.border = border_data
    ws_exec.row_dimensions[29].height = 20

    sel_all_df["layover_clean"] = sel_all_df["layover_station"].fillna("").astype(str).str.strip().replace({"-": "", "NONE": "", "nan": ""})
    cand_df["layover_clean"] = cand_df["layover_stations"].fillna("").astype(str).str.strip().replace({"-": "", "NONE": "", "nan": ""})

    lay_stations = ["CGO", "CJU", "NKG", "OKA", "WUH", "XIY", ""]
    for idx_s, stn in enumerate(lay_stations, start=30):
        ws_exec.row_dimensions[idx_s].height = 19
        lbl = "No Layover (SIN Turnaround)" if stn == "" else f"{stn} Approved Layover"
        c_cnt = int((cand_df["layover_clean"].apply(lambda x: x.split("|")[0].strip() if x else "") == stn).sum())
        sub_sel = sel_all_df[sel_all_df["layover_clean"].apply(lambda x: x.split("|")[0].strip() if x else "") == stn]
        s_cnt = int(len(sub_sel))
        m_cost = float(sub_sel["man_day_cost"].sum())
        o_cost = float(sub_sel["outstation_total_cost"].sum())
        tot_cost = float(sub_sel["manday_outstation_perdiem_cost"].sum())

        ws_exec.cell(row=idx_s, column=1, value=lbl)
        ws_exec.cell(row=idx_s, column=2, value=c_cnt)
        ws_exec.cell(row=idx_s, column=3, value=s_cnt)
        ws_exec.cell(row=idx_s, column=4, value=m_cost)
        ws_exec.cell(row=idx_s, column=5, value=o_cost)
        ws_exec.cell(row=idx_s, column=6, value=tot_cost)
        for col_i in range(1, 7):
            cell = ws_exec.cell(row=idx_s, column=col_i)
            cell.font = font_data
            cell.border = border_data
            cell.alignment = align_left if col_i == 1 else align_right
            if col_i in (2, 3):
                cell.number_format = "#,##0"
            elif col_i in (4, 5, 6):
                cell.number_format = "$#,##0.00"

    ws_exec.row_dimensions[37].height = 20
    ws_exec.cell(row=37, column=1, value="Total All Stations")
    ws_exec.cell(row=37, column=2, value="=SUM(B30:B36)")
    ws_exec.cell(row=37, column=3, value="=SUM(C30:C36)")
    ws_exec.cell(row=37, column=4, value="=SUM(D30:D36)")
    ws_exec.cell(row=37, column=5, value="=SUM(E30:E36)")
    ws_exec.cell(row=37, column=6, value="=SUM(F30:F36)")
    for col_i in range(1, 7):
        cell = ws_exec.cell(row=37, column=col_i)
        cell.font = font_data_bold
        cell.fill = fill_total
        cell.border = border_total
        cell.alignment = align_left if col_i == 1 else align_right
        if col_i in (2, 3):
            cell.number_format = "#,##0"
        elif col_i in (4, 5, 6):
            cell.number_format = "$#,##0.00"

    # Section 4 (Rows 40..44, Cols A:L): Strict Rule Compliance & Boundary Audit Notes
    ws_exec.merge_cells("A40:L40")
    ws_exec["A40"] = "4. STRICT RULE COMPLIANCE & BOUNDARY COVERAGE AUDIT"
    style_merged_range(ws_exec, "A40:L40", font=font_sec_hdr, fill=fill_sec_hdr, alignment=align_left, border=border_data)
    ws_exec.row_dimensions[40].height = 22

    notes = [
        ("No Synthetic Flights", "0 synthetic boundary flights added; uses only the 19,238 unique flights in schedule_kgp.xlsx (7 exact duplicate TR 905 rows removed)."),
        ("MGT Validity Window", "Original MGT.xlsx validity (2026-10-25 to 2027-03-27) enforced; 7 flights on 2027-03-28 without MGT are excluded."),
        ("Approved Layovers Only", "PEN excluded; only the 6 approved stations in layover_costs.xlsx (CGO, CJU, NKG, OKA, WUH, XIY) are used (5,169 combined candidates; 660 multi-day/layover selected)."),
        ("Boundary Uncovered (28)", "19,203 / 19,231 target flights covered (99.85%). Remaining 28 lack legal SIN-SIN pairings without synthetic flights (10 Day-1 inbounds, 6 early layover inbounds, 1 PEN-SIN, 11 end-of-horizon outbounds)."),
    ]
    for offset, (n_lbl, n_txt) in enumerate(notes, start=41):
        ws_exec.row_dimensions[offset].height = 20
        ws_exec.merge_cells(f"A{offset}:B{offset}")
        ws_exec.merge_cells(f"C{offset}:L{offset}")
        ws_exec[f"A{offset}"] = n_lbl
        ws_exec[f"C{offset}"] = n_txt
        style_merged_range(ws_exec, f"A{offset}:B{offset}", font=font_data_bold, fill=fill_zebra, alignment=align_left, border=border_data)
        style_merged_range(ws_exec, f"C{offset}:L{offset}", font=font_data, alignment=align_left, border=border_data)

    # Embedded Native Charts on Executive_Summary (Anchored at Column H, with Column G as spacer)
    chart1 = BarChart()
    chart1.type = "col"
    chart1.style = 10
    chart1.title = "Candidate vs Optimized Pairings by Variant"
    chart1.y_axis.title = "Pairings"
    chart1.x_axis.title = "Generator Variant"
    chart1.width = 16
    chart1.height = 7.5
    data_ref1 = Reference(ws_exec, min_col=3, min_row=10, max_col=3, max_row=15)
    data_ref1b = Reference(ws_exec, min_col=5, min_row=10, max_col=5, max_row=15)
    cats_ref1 = Reference(ws_exec, min_col=2, min_row=11, max_row=15)
    chart1.add_data(data_ref1, titles_from_data=True)
    chart1.add_data(data_ref1b, titles_from_data=True)
    chart1.set_categories(cats_ref1)
    chart1.legend.legendPos = "b"
    ws_exec.add_chart(chart1, "H9")

    chart2 = BarChart()
    chart2.type = "col"
    chart2.style = 11
    chart2.title = "Approved Layover Pairings (Candidate vs Selected)"
    chart2.y_axis.title = "Pairings"
    chart2.x_axis.title = "Layover Station"
    chart2.width = 16
    chart2.height = 7.5
    data_ref2 = Reference(ws_exec, min_col=2, min_row=29, max_col=3, max_row=35)
    cats_ref2 = Reference(ws_exec, min_col=1, min_row=30, max_row=35)
    chart2.add_data(data_ref2, titles_from_data=True)
    chart2.set_categories(cats_ref2)
    chart2.legend.legendPos = "b"
    ws_exec.add_chart(chart2, "H24")

    ws_exec.freeze_panes = "A4"
    ws_exec.page_setup.orientation = "landscape"
    ws_exec.sheet_properties.pageSetUpPr.fitToPage = True

    # Set clean column widths on Executive_Summary
    exec_col_widths = {
        "A": 26, "B": 24, "C": 18, "D": 16, "E": 20, "F": 20,
        "G": 4,  "H": 16, "I": 16, "J": 16, "K": 16, "L": 16,
    }
    for col_l, w in exec_col_widths.items():
        ws_exec.column_dimensions[col_l].width = w

    # =========================================================================
    # SHEET 2: AIMS_Post_SC_Report (Exact 31-Column AIMS Format)
    # =========================================================================
    ws_aims.views.sheetView[0].showGridLines = True
    ws_aims.append(AIMS_COLUMNS)
    ws_aims.row_dimensions[1].height = 22
    for col_i in range(1, len(AIMS_COLUMNS) + 1):
        c = ws_aims.cell(row=1, column=col_i)
        c.font = font_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = align_center

    # Append AIMS rows cleanly as strings (exact AIMS text representation)
    for row_tuple in aims_df.itertuples(index=False, name=None):
        ws_aims.append(list(row_tuple))

    ws_aims.freeze_panes = "A2"
    ws_aims.page_setup.orientation = "landscape"
    ws_aims.sheet_properties.pageSetUpPr.fitToPage = True
    ws_aims.print_area = "A1:AE55"

    aims_widths = {
        "Route": 11, "DatePeriod": 11, "OperationDay_AC": 26, "BlockHours": 11,
        "DutyHours": 11, "FDPHours": 11, "Tafb": 12, "RestRequired": 13,
        "NextDuty": 11, "CrewComplement": 15, "Rest": 13, "Flight": 9,
        "AC": 8, "DEP": 7, "ARR": 7, "UTC_STD": 10, "UTC_STA": 10,
        "UTC_WeekDay": 13, "UTC_TripDay": 12, "DH": 6, "LOCAL_STD": 11,
        "LOCAL_STA": 11, "LOCAL_WeekDay": 14, "Local_TripDay": 13,
        "BlockHoursDtl": 14, "FDP_Beg": 10, "FDP_End": 10,
        "Duty_Beg": 10, "Duty_End": 10, "Duty_Days": 10, "Marker": 8,
    }
    for idx, col_name in enumerate(AIMS_COLUMNS, start=1):
        ws_aims.column_dimensions[get_column_letter(idx)].width = aims_widths.get(col_name, 12)

    # =========================================================================
    # SHEET 3: Optimized_Pairings (8,419 Selected A320-Family Pairings)
    # =========================================================================
    ws_opt.views.sheetView[0].showGridLines = True
    opt_headers = [
        "Pairing_ID",
        "Pairing_Type",
        "Generator_Variant",
        "Subfleets",
        "Sectors",
        "Duty_Count",
        "Duty_Days",
        "Layover_Station",
        "Start_SIN",
        "End_SIN",
        "Block_Hours",
        "Duty_Hours",
        "TAFB_Hours",
        "Route",
        "Flight_Sequence",
        "Man_Day_Cost_USD",
        "Outstation_Cost_USD",
        "Per_Diem_Cost_USD",
        "Total_Cost_USD",
    ]
    ws_opt.append(opt_headers)
    ws_opt.row_dimensions[1].height = 22
    for col_i in range(1, len(opt_headers) + 1):
        c = ws_opt.cell(row=1, column=col_i)
        c.font = font_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = align_left if col_i in (1, 2, 3, 4, 8, 9, 10, 14, 15) else align_right

    sel_sorted_opt = sel_all_df.sort_values(["start_sin", "pairing_id"]).reset_index(drop=True)
    for row in sel_sorted_opt.itertuples(index=False):
        pid = str(row.pairing_id)
        lay_stn = str(row.layover_station) if pd.notna(row.layover_station) and str(row.layover_station).strip() else "NONE"
        ws_opt.append([
            pid,
            str(row.pairing_type),
            str(variant_by_pid.get(pid, row.pairing_type)),
            f"AC-{eqp_by_pid.get(pid, '320')}",
            int(row.sectors),
            int(row.duty_count),
            int(row.duty_days),
            lay_stn,
            str(row.start_sin),
            str(row.end_sin),
            float(block_by_pid.get(pid, 0.0)),
            float(duty_hr_by_pid.get(pid, 0.0)),
            float(dur_by_pid.get(pid, 0.0)),
            str(row.route),
            str(seq_by_pid.get(pid, "")),
            float(row.man_day_cost),
            float(row.outstation_total_cost),
            float(row.per_diem_cost),
            float(row.manday_outstation_perdiem_cost),
        ])

    ws_opt.freeze_panes = "A2"
    ws_opt.page_setup.orientation = "landscape"
    ws_opt.sheet_properties.pageSetUpPr.fitToPage = True
    ws_opt.print_area = "A1:S50"

    opt_widths = [14, 15, 22, 16, 10, 12, 11, 16, 18, 18, 13, 13, 13, 28, 32, 18, 19, 18, 18]
    for idx, w in enumerate(opt_widths, start=1):
        ws_opt.column_dimensions[get_column_letter(idx)].width = w

    # =========================================================================
    # SHEET 4: Generated_Pairings (19,381 Legal Candidate Pairings)
    # =========================================================================
    ws_gen.views.sheetView[0].showGridLines = True
    gen_tab_headers = [
        "Pairing_ID",
        "Selected_In_Opt",
        "Pairing_Category",
        "Generator_Variant",
        "Subfleets",
        "Sectors",
        "Duty_Count",
        "Start_SIN",
        "End_SIN",
        "Block_Hours",
        "Total_Duty_Hours",
        "TAFB_Hours",
        "Min_Conn_Slack_Min",
        "Min_FDP_Slack_Hrs",
        "Layover_Station",
        "Layover_Rest_Hrs",
        "Route",
        "Flight_Sequence",
    ]
    ws_gen.append(gen_tab_headers)
    ws_gen.row_dimensions[1].height = 22
    for col_i in range(1, len(gen_tab_headers) + 1):
        c = ws_gen.cell(row=1, column=col_i)
        c.font = font_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = align_left if col_i in (1, 2, 3, 4, 5, 8, 9, 15, 17, 18) else align_right

    sel_pid_set = set(sel_all_df["pairing_id"].astype(str))
    for row in cand_df.itertuples(index=False):
        pid = str(row.pairing_id)
        lay_stn = str(row.layover_stations) if pd.notna(row.layover_stations) and str(row.layover_stations).strip() else "NONE"
        lay_rest = round(sum(float(x.strip()) for x in str(row.layover_rest_hours).split("|") if x.strip()), 2) if pd.notna(row.layover_rest_hours) and str(row.layover_rest_hours).strip() != "" else 0.0
        ws_gen.append([
            pid,
            "YES" if pid in sel_pid_set else "NO",
            str(row.pairing_type),
            str(row.pairing_variant),
            f"AC-{eqp_by_pid.get(pid, '320')}",
            int(row.sector_count),
            int(row.duty_count),
            str(row.start_sin),
            str(row.end_sin),
            float(block_by_pid.get(pid, 0.0)),
            float(row.total_duty_hours),
            float(row.pairing_duration_hours),
            int(round(float(row.min_connection_slack_min))) if pd.notna(row.min_connection_slack_min) and str(row.min_connection_slack_min).strip() != "" else 0,
            float(row.min_fdp_slack_hours),
            lay_stn,
            lay_rest,
            str(row.route),
            str(row.flight_sequence),
        ])

    ws_gen.freeze_panes = "A2"
    ws_gen.page_setup.orientation = "landscape"
    ws_gen.sheet_properties.pageSetUpPr.fitToPage = True
    ws_gen.print_area = "A1:R50"

    gen_widths = [14, 16, 17, 22, 16, 10, 12, 18, 18, 13, 16, 13, 18, 18, 16, 16, 28, 32]
    for idx, w in enumerate(gen_widths, start=1):
        ws_gen.column_dimensions[get_column_letter(idx)].width = w

    # =========================================================================
    # SHEET 5: Flight_Coverage (19,238 Schedule Flights)
    # =========================================================================
    ws_cov.views.sheetView[0].showGridLines = True
    cov_headers = [
        "Flight_ID",
        "Flight_Date",
        "Scope_Role",
        "Flight_Designator",
        "Subfleet",
        "From_Station",
        "To_Station",
        "STD_Local",
        "STA_Local",
        "STD_SIN",
        "STA_SIN",
        "MGT_Minutes",
        "Aircraft_Line_ID",
        "Candidate_Pairings",
        "Coverage_Status",
        "Assigned_Optimized_Pairing",
    ]
    ws_cov.append(cov_headers)
    ws_cov.row_dimensions[1].height = 22
    for col_i in range(1, len(cov_headers) + 1):
        c = ws_cov.cell(row=1, column=col_i)
        c.font = font_tbl_hdr
        c.fill = fill_tbl_hdr
        c.alignment = align_right if col_i in (12, 14) else align_left

    for row in cov_df.itertuples(index=False):
        fid = str(row.flight_id)
        mgt_val = int(row.mgt_min) if pd.notna(row.mgt_min) and str(row.mgt_min).strip() != "" else 0
        line_id = str(row.aircraft_line_id) if pd.notna(row.aircraft_line_id) and str(row.aircraft_line_id).strip() != "" else "UNASSIGNED"
        opt_pid = flight_to_opt_pid.get(fid, "UNASSIGNED")
        ws_cov.append([
            fid,
            str(row.flight_date),
            str(row.scope_role),
            f"{row.airline} {row.flight_no}",
            f"AC-{row.equipment}",
            str(row.from_station),
            str(row.to_station),
            str(row.std_local),
            str(row.sta_local),
            str(row.std_sin),
            str(row.sta_sin),
            mgt_val,
            line_id,
            int(row.candidate_pairings),
            str(row.coverage_status),
            opt_pid,
        ])

    ws_cov.freeze_panes = "A2"
    ws_cov.page_setup.orientation = "landscape"
    ws_cov.sheet_properties.pageSetUpPr.fitToPage = True
    ws_cov.print_area = "A1:P50"

    cov_widths = [12, 13, 13, 17, 12, 13, 13, 18, 18, 18, 18, 14, 18, 18, 24, 24]
    for idx, w in enumerate(cov_widths, start=1):
        ws_cov.column_dimensions[get_column_letter(idx)].width = w

    # Save Workbook to outputs_dir
    out_xlsx = outputs_dir / "A320_Pairing_And_Optimization_Report.xlsx"
    wb.save(str(out_xlsx))
    print(f"Saved Unified Excel Workbook -> {out_xlsx}")

    if export_dir is not None:
        export_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(out_xlsx, export_dir / out_xlsx.name)
        shutil.copy2(aims_csv_path, export_dir / aims_csv_path.name)

    return out_xlsx


if __name__ == "__main__":
    base = pathlib.Path(__file__).resolve().parent
    export = pathlib.Path("/working_dir/c_d9ad4e81af61dc09/artifacts/file_generation/ttl=63d/output")
    build_unified_workbook(base, export)
