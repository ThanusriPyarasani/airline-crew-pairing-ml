#!/usr/bin/env python3
"""Subfleet 320 & A320-Family Crew Pairing + Time-Space Network (TSN) Optimization.

Integrates:
1. `tsn_builder.py` (`build_tsn`) to construct the Time-Space Network (TSN).
2. A320 Notional Cost Model extracted from `787 shared sheets.xlsx`:
   - Man-day Cost (`Man-day Cost` tab: A320 CPT = 510.20 SGD, FO = 274.62 SGD -> 784.82 / 785.00 SGD/day)
   - Outstation Hotel & Transport Cost (`Hotel & Outstation Cost` tab: CGO, CJU, NKG, WUH, XIY, OKA + SIN Layover Transport)
   - Per Diem Cost (`Per Diem` tab: China 95 SGD, Korea 155 SGD, Japan 170 SGD per pax; 20%/40%/40% local meal windows)
3. Restricted Master Problem (RMP) + Column Generation loop (`column_generation_loop`)
   and final MIP solve for Subfleet 320.
"""
from __future__ import annotations

from collections import defaultdict
from datetime import datetime, time as dt_time, timedelta
from itertools import islice
from pathlib import Path
import time
import numpy as np
import pandas as pd
from ortools.linear_solver import pywraplp

# ==============================================================================
# 1. A320 NOTIONAL COST TABLES (Picked Out from `787 shared sheets.xlsx`)
# ==============================================================================

A320_MANDAY_RATES = {
    "A320_CPT_exact": 10000.0 / 19.6,             # 510.2040816 SGD/day
    "FO_exact": (12.0 * 5950.0) / (52.0 * 5.0),   # 274.6153846 SGD/day
    "flight_deck_2crew_exact": (10000.0 / 19.6) + ((12.0 * 5950.0) / 260.0),  # 784.8194662 SGD/day
    "flight_deck_2crew_rounded": 785.0,           # 510 + 275 SGD/day (used in cost_parameters.csv)
    "CIC_exact": (12.0 * 2100.0) / 260.0,         # 96.9230769 SGD/day
    "CC_exact": (12.0 * 1270.0) / 260.0,          # 58.6153846 SGD/day
    "layover_transport_per_pilot": 44.0,          # 44 SGD per pilot -> 88 SGD per 2-pilot crew
    "layover_transport_2crew": 88.0,
    "turnaround_allowance_per_pilot": 22.0,       # 22 SGD per pilot -> 44 SGD per 2-pilot crew
    "turnaround_allowance_2crew": 44.0,
    "prod_incentive_base_2crew": 202.0,           # 120 CPT + 82 FO SGD/block hr
    "four_sector_allowance_2crew": 162.0,         # 96 CPT + 66 FO SGD
    "three_sector_allowance_2crew": 130.0,        # 77 CPT + 53 FO SGD
    "meal_lt_7h_2crew": 12.0,                     # 6 * 2 SGD
    "meal_7_10h_2crew": 19.0,                     # 9.5 * 2 SGD
    "meal_10_13h_2crew": 24.0,                    # 12 * 2 SGD
    "meal_ge_13h_2crew": 30.0,                    # 15 * 2 SGD
}

# Extracted from `Hotel & Outstation Cost` and `Per Diem` tabs in `787 shared sheets.xlsx`
A320_OUTSTATION_AND_PER_DIEM = {
    "CGO": {
        "region": "China",
        "country": "CN",
        "remarks": "A320",
        "crew_complement": 7,
        "currency": "CNY",
        "fx_rate": 0.1928325,
        "hotel_local": 500.0,
        "transport_local": 700.0,
        "hotel_sgd_fx_1room": 96.41625,
        "transport_sgd_fx_rt": 134.98275,
        "hotel_sgd_ref_1room": 95.00,
        "transport_sgd_ref_rt": 132.35,
        "hotel_2crew_per_night": 190.00,          # 2 * 95.00 SGD
        "transport_2crew_per_trip": 264.70,       # 2 * 132.35 SGD
        "per_diem_1pax": 95.0,
        "per_diem_2crew": 190.0,                  # 2 * 95.00 SGD
    },
    "CJU": {
        "region": "North Asia",
        "country": "KR",
        "remarks": "A320",
        "crew_complement": 6,
        "currency": "KRW",
        "fx_rate": 0.0009644856,
        "hotel_local": 117700.0,
        "transport_local": 0.0,
        "hotel_sgd_fx_1room": 113.5199551,
        "transport_sgd_fx_rt": 0.0,
        "hotel_sgd_ref_1room": 101.17,
        "transport_sgd_ref_rt": 0.0,
        "hotel_2crew_per_night": 202.34,          # 2 * 101.17 SGD
        "transport_2crew_per_trip": 0.0,
        "per_diem_1pax": 155.0,
        "per_diem_2crew": 310.0,                  # 2 * 155.00 SGD
    },
    "NKG": {
        "region": "China",
        "country": "CN",
        "remarks": "A320/B787",
        "crew_complement": 10,
        "currency": "CNY",
        "fx_rate": 0.1928325,
        "hotel_local": 320.0,
        "transport_local": 0.0,
        "hotel_sgd_fx_1room": 61.7064,
        "transport_sgd_fx_rt": 0.0,
        "hotel_sgd_ref_1room": 60.50,
        "transport_sgd_ref_rt": 0.0,
        "hotel_2crew_per_night": 121.00,          # 2 * 60.50 SGD
        "transport_2crew_per_trip": 0.0,
        "per_diem_1pax": 95.0,
        "per_diem_2crew": 190.0,                  # 2 * 95.00 SGD
    },
    "WUH": {
        "region": "China",
        "country": "CN",
        "remarks": "B787 (32Q in schedule)",
        "crew_complement": 10,
        "currency": "CNY",
        "fx_rate": 0.1928325,
        "hotel_local": 450.0,
        "transport_local": 1080.0,
        "hotel_sgd_fx_1room": 86.774625,
        "transport_sgd_fx_rt": 208.2591,
        "hotel_sgd_ref_1room": 85.00,
        "transport_sgd_ref_rt": 204.20,
        "hotel_2crew_per_night": 170.00,          # 2 * 85.00 SGD
        "transport_2crew_per_trip": 408.40,       # 2 * 204.20 SGD
        "per_diem_1pax": 95.0,
        "per_diem_2crew": 190.0,                  # 2 * 95.00 SGD
    },
    "XIY": {
        "region": "China",
        "country": "CN",
        "remarks": "A320",
        "crew_complement": 6,
        "currency": "CNY",
        "fx_rate": 0.1928325,
        "hotel_local": 400.0,
        "transport_local": 3000.0,
        "hotel_sgd_fx_1room": 77.133,
        "transport_sgd_fx_rt": 578.4975,
        "hotel_sgd_ref_1room": 75.63,
        "transport_sgd_ref_rt": 567.23,
        "hotel_2crew_per_night": 151.26,          # 2 * 75.63 SGD
        "transport_2crew_per_trip": 1134.46,      # 2 * 567.23 SGD
        "per_diem_1pax": 95.0,
        "per_diem_2crew": 190.0,                  # 2 * 95.00 SGD
    },
    "OKA": {
        "region": "North Asia",
        "country": "JP",
        "remarks": "A320",
        "crew_complement": 7,
        "currency": "JPY",
        "fx_rate": 0.0080483545,
        "hotel_local": 10000.0,
        "transport_local": 44000.0,
        "hotel_sgd_fx_1room": 80.483545,
        "transport_sgd_fx_rt": 354.127598,
        "hotel_sgd_ref_1room": 80.67,
        "transport_sgd_ref_rt": 354.95,
        "hotel_2crew_per_night": 161.34,          # 2 * 80.67 SGD
        "transport_2crew_per_trip": 709.90,       # 2 * 354.95 SGD
        "per_diem_1pax": 170.0,
        "per_diem_2crew": 340.0,                  # 2 * 170.00 SGD
    },
}

# Meal windows in overseas station local time (inclusive overlap):
# - Breakfast (20%): 07:30 - 08:30
# - Lunch     (40%): 13:00 - 14:00
# - Dinner    (40%): 19:00 - 20:00
PER_DIEM_MEAL_WINDOWS = [
    ("breakfast", dt_time(7, 30), dt_time(8, 30), 0.20),
    ("lunch",     dt_time(13, 0), dt_time(14, 0), 0.40),
    ("dinner",    dt_time(19, 0), dt_time(20, 0), 0.40),
]


def compute_layover_outstation_and_per_diem(
    arr_local: pd.Timestamp | datetime,
    dep_local: pd.Timestamp | datetime,
    station: str,
    use_fx_cols: bool = False,
) -> dict:
    """Compute hotel nights, outstation hotel/transport cost, and meal-window per diem at a layover station."""
    stn_info = A320_OUTSTATION_AND_PER_DIEM.get(station)
    if stn_info is None:
        return {
            "station": station,
            "hotel_nights": 0,
            "hotel_cost": 0.0,
            "outstation_transport_cost": 0.0,
            "sin_layover_transport_cost": 0.0,
            "per_diem_multiplier": 0.0,
            "per_diem_cost": 0.0,
            "total_outstation_cost": 0.0,
        }

    # Hotel nights = calendar date difference in station local time (min 1 for overnight layover)
    hotel_nights = max(1, (dep_local.date() - arr_local.date()).days)

    if use_fx_cols:
        hotel_rate_2crew = 2.0 * stn_info["hotel_sgd_fx_1room"]
        transport_rate_2crew = 2.0 * stn_info["transport_sgd_fx_rt"]
    else:
        hotel_rate_2crew = stn_info["hotel_2crew_per_night"]
        transport_rate_2crew = stn_info["transport_2crew_per_trip"]

    hotel_cost = hotel_nights * hotel_rate_2crew
    outstation_transport_cost = transport_rate_2crew
    sin_layover_transport_cost = A320_MANDAY_RATES["layover_transport_2crew"]

    # Meal-window per diem calculation across each calendar date from arrival to departure
    per_diem_mult = 0.0
    cur_date = arr_local.date()
    end_date = dep_local.date()
    while cur_date <= end_date:
        for _, w_start, w_end, weight in PER_DIEM_MEAL_WINDOWS:
            win_s = datetime.combine(cur_date, w_start)
            win_e = datetime.combine(cur_date, w_end)
            # Crew is in station during [arr_local, dep_local]; check overlap with [win_s, win_e]
            if arr_local <= win_e and dep_local >= win_s:
                per_diem_mult += weight
        cur_date += timedelta(days=1)

    per_diem_mult = round(per_diem_mult, 4)
    per_diem_cost = per_diem_mult * stn_info["per_diem_2crew"]

    return {
        "station": station,
        "hotel_nights": hotel_nights,
        "hotel_cost": hotel_cost,
        "outstation_transport_cost": outstation_transport_cost,
        "sin_layover_transport_cost": sin_layover_transport_cost,
        "per_diem_multiplier": per_diem_mult,
        "per_diem_cost": per_diem_cost,
        "total_outstation_cost": hotel_cost + outstation_transport_cost + sin_layover_transport_cost,
    }


# ==============================================================================
# 2. TIME-SPACE NETWORK (TSN) BUILDER (from tsn_builder.py)
# ==============================================================================

def build_tsn_nodes(df: pd.DataFrame, start_of_day: pd.Timestamp, end_of_horizon: pd.Timestamp):
    """Build TSN event nodes: (airport, time, event_type, eqp) where event_type in {'DEP', 'ARR'}."""
    event_points = set()
    for _, r in df.iterrows():
        eqp = r["Eqp"]
        event_points.add((r["From"], r["STD"], "DEP", eqp))
        event_points.add((r["To"],   r["RT"],  "ARR", eqp))

    sorted_events = sorted(event_points, key=lambda x: (x[0], x[3], x[1], x[2]))
    node_map = {nt: i for i, nt in enumerate(sorted_events)}
    nodes = list(sorted_events)

    SSRC_ID = {}
    SSNK_ID = {}
    for eqp in df["Eqp"].unique():
        SSRC_ID[eqp] = len(nodes)
        nodes.append(("SSRC", start_of_day, "SRC", eqp))
        SSNK_ID[eqp] = len(nodes)
        nodes.append(("SSNK", end_of_horizon, "SNK", eqp))

    return nodes, node_map, SSRC_ID, SSNK_ID


def build_flight_arcs(df: pd.DataFrame, node_map: dict) -> list[dict]:
    """Create one directed FLIGHT arc per schedule leg: (From, STD, DEP) -> (To, RT, ARR)."""
    flight_arcs = []
    for _, r in df.iterrows():
        flight_arcs.append({
            "tail": node_map[(r["From"], r["STD"], "DEP", r["Eqp"])],
            "head": node_map[(r["To"],   r["RT"],  "ARR", r["Eqp"])],
            "type": "FLIGHT",
            "flight_id": r["flight_id"],
            "flight_code": r["flight_code"],
            "Flt Num": r["Flt Num"],
            "eqp": r["Eqp"],
        })
    return flight_arcs


def build_ground_and_super_arcs(
    node_map: dict,
    nodes: list,
    SSRC_ID: dict,
    SSNK_ID: dict,
    base_airports_dict: dict,
) -> list[dict]:
    """Create sequential station GROUND arcs and SSRC_ARC / SSNK_ARC super-source/sink arcs."""
    arcs = []
    airport_nodes = defaultdict(list)

    for (airport, t_stamp, etype, eqp), nid in node_map.items():
        airport_nodes[(airport, eqp)].append((t_stamp, etype, nid))

    for (airport, eqp), timeline in airport_nodes.items():
        timeline.sort(key=lambda x: (x[0], x[1]))

        for i in range(len(timeline) - 1):
            t1, _, u = timeline[i]
            t2, _, v = timeline[i + 1]
            arcs.append({
                "tail": u,
                "head": v,
                "type": "GROUND",
                "gap": t2 - t1,
                "eqp": eqp,
            })

        first_node = timeline[0][2]
        last_node = timeline[-1][2]
        arcs.append({
            "tail": SSRC_ID[eqp],
            "head": first_node,
            "type": "SSRC_ARC",
            "eqp": eqp,
        })
        arcs.append({
            "tail": last_node,
            "head": SSNK_ID[eqp],
            "type": "SSNK_ARC",
            "eqp": eqp,
        })

    return arcs


def build_tsn(df: pd.DataFrame, base_airports_dict: dict):
    """Build complete multi-equipment Time-Space Network (nodes, arcs, SSRC_ID, SSNK_ID)."""
    start_of_day = df["STD"].min() - pd.Timedelta(hours=1)
    end_of_horizon = df["RT"].max() + pd.Timedelta(hours=1)
    nodes, node_map, SSRC_ID, SSNK_ID = build_tsn_nodes(df, start_of_day, end_of_horizon)
    flight_arcs = build_flight_arcs(df, node_map)
    ground_arcs = build_ground_and_super_arcs(
        node_map=node_map,
        nodes=nodes,
        SSRC_ID=SSRC_ID,
        SSNK_ID=SSNK_ID,
        base_airports_dict=base_airports_dict,
    )
    arcs = flight_arcs + ground_arcs
    return nodes, arcs, SSRC_ID, SSNK_ID


def get_time_band_key(dt) -> str:
    """Return FDP reporting time band key in local time."""
    hour = dt.hour
    if 6 <= hour < 8:
        return "0600-0759"
    elif 8 <= hour < 15:
        return "0800-1459"
    elif 15 <= hour < 22:
        return "1500-2159"
    else:
        return "2200-0559"


# ==============================================================================
# 3. PAIRING COST FUNCTION (Man-Day, Outstation, Per Diem + Full Contractual)
# ==============================================================================

def compute_pairing_cost(
    pairing: list[dict],
    pairing_metadata: dict | None = None,
    duty_limits: dict | None = None,
    flight_id_to_dict: dict | None = None,
    config: dict | None = None,
    duty_end_buffer_3: int = 30,
    duty_end_buffer_4: int = 30,
    get_time_band_key=get_time_band_key,
    layover_costs_df: pd.DataFrame | None = None,
    pairing_id: int | str | None = None,
    swap_options: str | None = None,
    cost_mode: str = "manday_outstation_perdiem",
    use_exact_manday: bool = False,
) -> tuple[float, dict]:
    """Compute A320 pairing cost and detailed breakdown using `787 shared sheets.xlsx` rates.

    Parameters
    ----------
    cost_mode : {
        "manday_outstation_perdiem",
        "manday_outstation_perdiem_plus_wasted",
        "contractual_only",
        "combined",
        "notional_only",
    }
        - "manday_outstation_perdiem": Strictly the 3 user-specified A320 notional cost
          pillars from `787 shared sheets.xlsx`:
          (1) Man-day cost (785.00 SGD/day or exact 784.82 SGD/day for 1 A320 CPT + 1 FO),
          (2) Outstation cost (hotel + outstation ground transport + SIN layover transport),
          (3) Per diem cost (20%/40%/40% overseas meal windows).
        - "manday_outstation_perdiem_plus_wasted": Above 3 pillars + wasted ground/FDP penalty.
        - "contractual_only": All A320 sheet contractual items (Man-day + Outstation + Per Diem
          + Block Productivity + Turnaround Allowance + 3/4-Sector Allowance + Meal Subsidy).
        - "combined": All A320 sheet contractual items + wasted ground/FDP efficiency penalty.
        - "notional_only": Man-day + wasted ground/FDP efficiency penalty.
    """
    if config is None:
        config = {}

    sorted_flights = sorted(pairing, key=lambda x: x["STD"])
    n_sectors = len(sorted_flights)
    first_f = sorted_flights[0]
    last_f = sorted_flights[-1]

    duty_start_buf = float(config.get("duty_start_buffer", 60))
    rep_end_buf = float(config.get("reported_duty_end_buffer", 30))
    fdp_end_buf = float(config.get("fdp_end_buffer", 0))

    # Split into duties whenever ground gap > 10 hours (layover rest)
    duties: list[list[dict]] = []
    cur_duty = [sorted_flights[0]]
    layover_events = []

    for i in range(n_sectors - 1):
        curr_f = sorted_flights[i]
        next_f = sorted_flights[i + 1]
        gap_mins = (next_f["STD"] - curr_f["STA"]).total_seconds() / 60.0
        if gap_mins >= 10 * 60 and curr_f["To"] != "SIN":
            duties.append(cur_duty)
            cur_duty = [next_f]
            layover_events.append(
                compute_layover_outstation_and_per_diem(
                    arr_local=curr_f["STA_local"],
                    dep_local=next_f["STD_local"],
                    station=curr_f["To"],
                )
            )
        elif gap_mins >= 22 * 60 and curr_f["To"] == "SIN":
            duties.append(cur_duty)
            cur_duty = [next_f]
        else:
            cur_duty.append(next_f)
    duties.append(cur_duty)

    is_layover = len(layover_events) > 0

    # Duty & FDP metrics across duties
    total_actual_duty_hrs = 0.0
    total_fdp_hrs = 0.0
    total_fdp_limit_hrs = 0.0
    first_duty_start_local = sorted_flights[0]["STD_local"] - timedelta(minutes=duty_start_buf)
    first_band_key = get_time_band_key(first_duty_start_local)

    for d_flights in duties:
        d_first = d_flights[0]
        d_last = d_flights[-1]
        d_start = d_first["STD"] - timedelta(minutes=duty_start_buf)
        d_start_loc = d_first["STD_local"] - timedelta(minutes=duty_start_buf)
        d_end = d_last["STA"] + timedelta(minutes=rep_end_buf)
        d_fdp_end = d_last["STA"] + timedelta(minutes=fdp_end_buf)

        d_act_hrs = (d_end - d_start).total_seconds() / 3600.0
        d_fdp_hrs = (d_fdp_end - d_start).total_seconds() / 3600.0
        b_key = get_time_band_key(d_start_loc)
        s_idx = min(max(len(d_flights) - 1, 0), 7)
        d_lim = float(duty_limits[b_key][s_idx]) if duty_limits else 13.0

        total_actual_duty_hrs += d_act_hrs
        total_fdp_hrs += d_fdp_hrs
        total_fdp_limit_hrs += d_lim

    block_hrs = sum((f["STA"] - f["STD"]).total_seconds() / 3600.0 for f in sorted_flights)

    # Wasted ground time (within each duty) and unused FDP slack
    unutilized_spoke_hrs = 0.0
    unutilized_hub_hrs = 0.0
    total_sit_hrs = 0.0

    for d_flights in duties:
        for i in range(len(d_flights) - 1):
            curr_f = d_flights[i]
            next_f = d_flights[i + 1]
            gap_mins = (next_f["STD"] - curr_f["STA"]).total_seconds() / 60.0
            total_sit_hrs += gap_mins / 60.0
            if curr_f["To"] == "SIN":
                min_mgt = float(config.get("sin_min_mgt", 50))
                if curr_f["Eqp"] != next_f["Eqp"]:
                    min_mgt = max(min_mgt, float(config.get("line_change_mgt", 90)))
                req_mgt = max(float(curr_f.get("MGT", min_mgt)), min_mgt)
                excess_mins = max(0.0, gap_mins - req_mgt)
                unutilized_hub_hrs += excess_mins / 60.0
            else:
                min_mgt = float(config.get("spoke_min_mgt", 45))
                req_mgt = max(float(curr_f.get("MGT", min_mgt)), min_mgt)
                excess_mins = max(0.0, gap_mins - req_mgt)
                unutilized_spoke_hrs += excess_mins / 60.0

    fdp_wasted_hrs = max(0.0, total_fdp_limit_hrs - total_fdp_hrs)

    hub_scale = float(config.get("unutilized_hub_time_cost_scaling", 20.0))
    spoke_scale = float(config.get("unutilized_spoke_time_cost_scaling", 40.0))
    fdp_scale = float(config.get("fdp_wasted_cost_scaling", 1.0))

    hub_wasted_cost = hub_scale * unutilized_hub_hrs
    spoke_wasted_cost = spoke_scale * unutilized_spoke_hrs
    fdp_wasted_cost = fdp_scale * fdp_wasted_hrs
    efficiency_penalty = hub_wasted_cost + spoke_wasted_cost + fdp_wasted_cost

    # 1. Man-day Cost (from `Man-day Cost` tab: A320 CPT + FO)
    duty_days = (last_f["STA"].date() - first_f["STD"].date()).days + 1
    manday_unit = (
        A320_MANDAY_RATES["flight_deck_2crew_exact"]
        if use_exact_manday
        else float(config.get("man_day_cost", A320_MANDAY_RATES["flight_deck_2crew_rounded"]))
    )
    man_day_cost = duty_days * manday_unit

    # 2. Outstation Cost (Hotel + Outstation Ground Transport + SIN Layover Transport)
    hotel_nights = sum(ev["hotel_nights"] for ev in layover_events)
    hotel_cost = sum(ev["hotel_cost"] for ev in layover_events)
    outstation_transport_cost = sum(ev["outstation_transport_cost"] for ev in layover_events)
    sin_layover_transport_cost = sum(ev["sin_layover_transport_cost"] for ev in layover_events)
    outstation_total_cost = hotel_cost + outstation_transport_cost + sin_layover_transport_cost

    # 3. Per Diem Cost (Layover Station Meal Windows: 20% B, 40% L, 40% D)
    per_diem_mult = sum(ev["per_diem_multiplier"] for ev in layover_events)
    per_diem_cost = sum(ev["per_diem_cost"] for ev in layover_events)

    # Core 3-Pillar Notional Cost requested by user (Man-day + Outstation + Per Diem)
    manday_outstation_perdiem_cost = man_day_cost + outstation_total_cost + per_diem_cost

    # Additional Contractual Allowances from `Man-day Cost` tab
    if total_actual_duty_hrs < 7.0 - 1e-9:
        meal_cost = float(config.get("meal_subsidy_7", 12.0))
    elif total_actual_duty_hrs < 10.0 - 1e-9:
        meal_cost = float(config.get("meal_subsidy_7_10", 19.0))
    elif total_actual_duty_hrs < 13.0 - 1e-9:
        meal_cost = float(config.get("meal_subsidy_10_13", 24.0))
    else:
        meal_cost = float(config.get("meal_subsidy_13", 30.0))

    ds_mins = first_duty_start_local.hour * 60 + first_duty_start_local.minute
    sta_last_mins = last_f["STA"].hour * 60 + last_f["STA"].minute
    is_early_report = 0 <= ds_mins <= (7 * 60 + 30)
    is_late_arrival = sta_last_mins >= (22 * 60) or sta_last_mins <= (5 * 60 + 30)
    turnaround_cost = (
        float(config.get("turnaround_allowance", 44.0))
        if (is_early_report or is_late_arrival)
        else 0.0
    )

    four_sector_cost = (
        float(config.get("four_sector_allowance", 162.0)) if n_sectors == 4 else 0.0
    )
    three_sector_cost = (
        float(config.get("three_sector_allowance", 130.0))
        if any(len(d) == 3 for d in duties)
        else 0.0
    )
    mult_cost = (
        float(config.get("MULT_cost", 100.0))
        if len({f["Eqp"] for f in sorted_flights}) > 1
        else 0.0
    )

    if 60 <= ds_mins < 300:
        prod_rate = float(config.get("productivity_incentive_tier_C", 208.0))
    else:
        prod_rate = float(config.get("productivity_incentive_tier_B", 202.0))
    block_cost = block_hrs * prod_rate

    total_cost_without_eff = (
        manday_outstation_perdiem_cost
        + block_cost
        + meal_cost
        + turnaround_cost
        + four_sector_cost
        + mult_cost
    )
    notional_only_cost = man_day_cost + efficiency_penalty

    if cost_mode == "manday_outstation_perdiem":
        total_cost = manday_outstation_perdiem_cost
    elif cost_mode == "manday_outstation_perdiem_plus_wasted":
        total_cost = manday_outstation_perdiem_cost + efficiency_penalty
    elif cost_mode == "notional_only":
        total_cost = notional_only_cost
    elif cost_mode == "contractual_only":
        total_cost = total_cost_without_eff
    else:
        total_cost = total_cost_without_eff + efficiency_penalty

    breakdown = {
        "pairing_id": pairing_id,
        "duty_days": duty_days,
        "duty_count": len(duties),
        "sectors": n_sectors,
        "is_layover": is_layover,
        "layover_station": ",".join(ev["station"] for ev in layover_events) if layover_events else "-",
        "hotel_nights": hotel_nights,
        "duty_start_local": first_duty_start_local.strftime("%H:%M"),
        "duty_end_local": (last_f["STA_local"] + timedelta(minutes=rep_end_buf)).strftime("%H:%M"),
        "fdp_band": first_band_key,
        "block_hours": block_hrs,
        "actual_duty_hours": total_actual_duty_hrs,
        "fdp_hours": total_fdp_hrs,
        "fdp_limit_hours": total_fdp_limit_hrs,
        "total_sit_hours": total_sit_hrs,
        "unutilized_hub_hours": unutilized_hub_hrs,
        "unutilized_spoke_hours": unutilized_spoke_hrs,
        "fdp_wasted_hours": fdp_wasted_hrs,
        "hub_wasted_cost": hub_wasted_cost,
        "spoke_wasted_cost": spoke_wasted_cost,
        "fdp_wasted_cost": fdp_wasted_cost,
        "efficiency_penalty": efficiency_penalty,
        "man_day_cost": man_day_cost,
        "hotel_cost": hotel_cost,
        "outstation_transport_cost": outstation_transport_cost,
        "sin_layover_transport_cost": sin_layover_transport_cost,
        "outstation_total_cost": outstation_total_cost,
        "per_diem_multiplier": per_diem_mult,
        "per_diem_cost": per_diem_cost,
        "manday_outstation_perdiem_cost": manday_outstation_perdiem_cost,
        "block_cost": block_cost,
        "meal_cost": meal_cost,
        "turnaround_cost": turnaround_cost,
        "three_sector_cost": three_sector_cost,
        "four_sector_cost": four_sector_cost,
        "mult_cost": mult_cost,
        "total_cost_without_eff": total_cost_without_eff,
        "notional_only_cost": notional_only_cost,
        "total_cost": total_cost,
    }
    return total_cost, breakdown


# ==============================================================================
# 4. RMP + COLUMN GENERATION + MIP OPTIMIZATION (from 320_notebook_2.ipynb)
# ==============================================================================

def is_multiday_pairing(pairing: list[dict]) -> bool:
    return len({f["STD"].date() for f in pairing}) > 1


def pairing_to_key(pairing: list[dict]) -> tuple:
    key = []
    for elt in pairing:
        if isinstance(elt, (list, tuple)):
            for sub in elt:
                key.append(sub.get("flight_id") if isinstance(sub, dict) else sub)
        else:
            key.append(elt.get("flight_id") if isinstance(elt, dict) else elt)
    return tuple(key)


def build_arc_indices(arcs: list[dict]) -> dict[str, list[int]]:
    flight_id_to_arc_indices = defaultdict(list)
    for i, a in enumerate(arcs):
        if a["type"] == "FLIGHT":
            fid = a.get("flight_id")
            if fid is not None:
                flight_id_to_arc_indices[fid].append(i)
    return flight_id_to_arc_indices


def build_node_incidence(arcs: list[dict]) -> tuple[dict[int, list[int]], dict[int, list[int]]]:
    in_arcs = defaultdict(list)
    out_arcs = defaultdict(list)
    for i, a in enumerate(arcs):
        in_arcs[a["head"]].append(i)
        out_arcs[a["tail"]].append(i)
    return in_arcs, out_arcs


def find_ground_path(
    start_node: int,
    end_node: int,
    arcs: list[dict],
    node_out_arcs: dict[int, list[int]],
    eqp: str,
) -> list[int]:
    path = []
    curr = start_node
    while curr != end_node:
        potential_arcs = [
            idx
            for idx in node_out_arcs.get(curr, [])
            if arcs[idx]["type"] == "GROUND" and arcs[idx]["eqp"] == eqp
        ]
        if not potential_arcs:
            break
        next_arc_idx = potential_arcs[0]
        path.append(next_arc_idx)
        curr = arcs[next_arc_idx]["head"]
        if len(path) > 100:
            break
    return path


def map_pairing_to_arcs(
    pairing: list[dict],
    flight_id_to_arc_indices: dict[str, list[int]],
    arcs: list[dict],
    node_out_arcs: dict[int, list[int]],
) -> set[int]:
    arcs_set = set()
    sorted_flights = sorted(pairing, key=lambda x: x["STD"])

    for i, f in enumerate(sorted_flights):
        curr_eqp = f["Eqp"]
        matched = [
            idx
            for idx in flight_id_to_arc_indices.get(f["flight_id"], [])
            if arcs[idx]["eqp"] == curr_eqp
        ]
        if not matched:
            raise RuntimeError(f"No arc for flight {f['flight_id']} with eqp {curr_eqp}")
        flight_arc_idx = matched[0]
        arcs_set.add(flight_arc_idx)

        if i < len(sorted_flights) - 1:
            next_f = sorted_flights[i + 1]
            if next_f["Eqp"] == curr_eqp:
                if is_multiday_pairing(sorted_flights):
                    gap = next_f["STD"] - f["STA"]
                    if gap.total_seconds() > 12 * 3600:
                        continue
                current_node = arcs[flight_arc_idx]["head"]
                target_arc_idx = next(
                    idx
                    for idx in flight_id_to_arc_indices[next_f["flight_id"]]
                    if arcs[idx]["eqp"] == curr_eqp
                )
                target_node = arcs[target_arc_idx]["tail"]
                path = find_ground_path(current_node, target_node, arcs, node_out_arcs, curr_eqp)
                arcs_set.update(path)
    return arcs_set


def prepare_rmp_data(
    arcs: list[dict],
    node_out_arcs: dict[int, list[int]],
    pairings: list[list[dict]],
    pairings_metadata: list[dict],
    duty_limits: dict,
    flight_id_to_dict: dict,
    cost_config: dict,
    cost_mode: str = "manday_outstation_perdiem",
) -> tuple[dict[int, set[int]], dict[int, float], dict[int, dict]]:
    flight_id_to_arc_indices = build_arc_indices(arcs)
    pairing_to_arcs = {}
    pairing_costs = {}
    pairing_breakdowns = {}

    for pid, (pairing, metadata) in enumerate(zip(pairings, pairings_metadata)):
        pairing_to_arcs[pid] = map_pairing_to_arcs(
            pairing, flight_id_to_arc_indices, arcs, node_out_arcs
        )
        cost, breakdown = compute_pairing_cost(
            pairing=pairing,
            pairing_metadata=metadata,
            duty_limits=duty_limits,
            flight_id_to_dict=flight_id_to_dict,
            config=cost_config,
            pairing_id=pid,
            cost_mode=cost_mode,
        )
        pairing_costs[pid] = cost
        pairing_breakdowns[pid] = breakdown

    return pairing_to_arcs, pairing_costs, pairing_breakdowns


def build_and_solve_rmp(
    arcs: list[dict],
    nodes: list[tuple],
    node_in_arcs: dict[int, list[int]],
    node_out_arcs: dict[int, list[int]],
    pairing_to_arcs: dict[int, set[int]],
    pairing_costs: dict[int, float],
    pairing_id_to_flights: dict[int, list[dict]],
    SSRC_ID: dict[str, int],
    SSNK_ID: dict[str, int],
    subtype_avail: dict[str, int],
    cost_config: dict,
    grounded_aircraft_arcs: dict | None = None,
    mip: bool = False,
    soft_fleet_limit: bool = True,
    timelimit_sec: int = 600,
) -> dict:
    """Build and solve the RMP (LP relaxation or final MIP) using OR-Tools HiGHS."""
    solver = pywraplp.Solver.CreateSolver("HIGHS_MIP" if mip else "HIGHS_LP")
    if timelimit_sec:
        solver.SetTimeLimit(int(timelimit_sec * 1000))
    inf = solver.infinity()

    UNCOVERED_FLIGHT_PENALTY = 1000000.0
    FLEET_SLACK_PENALTY = float(cost_config.get("fleet_slack_penalty", 50000.0))

    A_f = [i for i, a in enumerate(arcs) if a["type"] == "FLIGHT"]
    A_f_set = set(A_f)
    A_g = [
        i
        for i, a in enumerate(arcs)
        if a["type"] in ("GROUND", "SSRC_ARC", "SSNK_ARC")
    ]
    P_ids = sorted(pairing_to_arcs.keys())

    if mip:
        x = {i: solver.IntVar(0.0, 1.0, f"x_{i}") for i in A_f}
        g = {i: solver.NumVar(0.0, inf, f"g_{i}") for i in A_g}
        y = {p: solver.BoolVar(f"y_{p}") for p in P_ids}
    else:
        x = {i: solver.NumVar(0.0, 1.0, f"x_{i}") for i in A_f}
        g = {i: solver.NumVar(0.0, inf, f"g_{i}") for i in A_g}
        y = {p: solver.NumVar(0.0, 1.0, f"y_{p}") for p in P_ids}

    flightcode_to_pairings = defaultdict(list)
    for pid in P_ids:
        for f in pairing_id_to_flights[pid]:
            flightcode_to_pairings[f["flight_code"]].append(pid)

    F_set = sorted(flightcode_to_pairings.keys())
    if mip:
        u = {fc: solver.BoolVar(f"u_{fc}") for fc in F_set}
    else:
        u = {fc: solver.NumVar(0.0, 1.0, f"u_{fc}") for fc in F_set}

    ssrc_arcs_by_eqp = defaultdict(list)
    for i, a in enumerate(arcs):
        if a["type"] == "SSRC_ARC":
            ssrc_arcs_by_eqp[a["eqp"]].append(i)

    fleet_slack = (
        {eqp: solver.NumVar(0.0, inf, f"fleet_slack_{eqp}") for eqp in ssrc_arcs_by_eqp}
        if soft_fleet_limit
        else {}
    )

    obj = solver.Objective()
    for p in P_ids:
        obj.SetCoefficient(y[p], float(pairing_costs[p]) * 100.0)
    for eqp, arc_list in ssrc_arcs_by_eqp.items():
        for i in arc_list:
            obj.SetCoefficient(g[i], 100000.0)
        if soft_fleet_limit:
            obj.SetCoefficient(fleet_slack[eqp], FLEET_SLACK_PENALTY)
    for fc in F_set:
        obj.SetCoefficient(u[fc], UNCOVERED_FLIGHT_PENALTY)
    obj.SetMinimization()

    # A. Flow Balance Constraints
    super_nodes = set(SSRC_ID.values()) | set(SSNK_ID.values())
    for n in range(len(nodes)):
        if n in super_nodes:
            continue
        inflow = node_in_arcs.get(n, [])
        outflow = node_out_arcs.get(n, [])
        if not inflow and not outflow:
            continue
        ct = solver.Constraint(0.0, 0.0, f"flow_{n}")
        for i in inflow:
            ct.SetCoefficient(x[i] if i in A_f_set else g[i], 1.0)
        for i in outflow:
            ct.SetCoefficient(x[i] if i in A_f_set else g[i], -1.0)

    # B. Arc and Pairing Linking Constraints
    grounded_arc_set = set()
    if grounded_aircraft_arcs:
        for info in grounded_aircraft_arcs.values():
            grounded_arc_set.update(info["arcs"])

    arcs_pairing_list = defaultdict(list)
    for pid, aset in pairing_to_arcs.items():
        for i in aset:
            arcs_pairing_list[i].append(pid)

    link_f_cts = {}
    link_g_cts = {}
    for a_idx in range(len(arcs)):
        pids = arcs_pairing_list.get(a_idx, [])
        if not pids:
            continue
        if a_idx in A_f_set:
            ct = solver.Constraint(0.0, 0.0, f"link_f_{a_idx}")
            ct.SetCoefficient(x[a_idx], 1.0)
            for p in pids:
                ct.SetCoefficient(y[p], -1.0)
            link_f_cts[a_idx] = ct
        else:
            if a_idx in grounded_arc_set:
                continue
            ct = solver.Constraint(0.0, inf, f"link_g_{a_idx}")
            ct.SetCoefficient(g[a_idx], 1.0)
            for p in pids:
                ct.SetCoefficient(y[p], -1.0)
            link_g_cts[a_idx] = ct

    # C. Flight Coverage Constraints
    flight_cover_cts = {}
    for fc in F_set:
        pids = flightcode_to_pairings[fc]
        ct = solver.Constraint(1.0, 1.0, f"cover_{fc}")
        for p in pids:
            ct.SetCoefficient(y[p], 1.0)
        ct.SetCoefficient(u[fc], 1.0)
        flight_cover_cts[fc] = ct

    covered_flight_codes = set(F_set)
    missing_code_groups = defaultdict(set)
    for i in A_f:
        fcode = arcs[i]["flight_code"]
        if fcode not in covered_flight_codes:
            missing_code_groups[fcode].add(i)
    for fcode, arc_indices in missing_code_groups.items():
        ct = solver.Constraint(-inf, 1.0, f"miss_{fcode}")
        for i in arc_indices:
            ct.SetCoefficient(x[i], 1.0)

    # D. Fleet Limit Constraints
    for eqp, arc_list in ssrc_arcs_by_eqp.items():
        ct = solver.Constraint(-inf, float(subtype_avail[eqp]), f"fleet_{eqp}")
        for i in arc_list:
            ct.SetCoefficient(g[i], 1.0)
        if soft_fleet_limit:
            ct.SetCoefficient(fleet_slack[eqp], -1.0)

    # E. Grounded Aircraft Constraints
    if grounded_aircraft_arcs:
        for cname, info in grounded_aircraft_arcs.items():
            reduction = float(info.get("reduction", 1.0))
            for arc_idx in info["arcs"]:
                pids = arcs_pairing_list.get(arc_idx, [])
                ct = solver.Constraint(reduction, inf, f"grounded_{cname}_{arc_idx}")
                ct.SetCoefficient(g[arc_idx], 1.0)
                for p in pids:
                    ct.SetCoefficient(y[p], -1.0)

    t0 = time.time()
    status = solver.Solve()
    solve_time = time.time() - t0

    status_map = {
        pywraplp.Solver.OPTIMAL: "OPTIMAL",
        pywraplp.Solver.FEASIBLE: "FEASIBLE",
        pywraplp.Solver.INFEASIBLE: "INFEASIBLE",
        pywraplp.Solver.UNBOUNDED: "UNBOUNDED",
        pywraplp.Solver.ABNORMAL: "ABNORMAL",
        pywraplp.Solver.NOT_SOLVED: "NOT_SOLVED",
    }

    y_vals = {p: float(y[p].solution_value()) for p in P_ids}
    x_vals = {i: float(x[i].solution_value()) for i in A_f}
    g_vals = {i: float(g[i].solution_value()) for i in A_g}
    u_vals = {fc: float(u[fc].solution_value()) for fc in F_set}

    if not mip:
        duals = {fc: float(flight_cover_cts[fc].dual_value()) for fc in F_set}
        arc_duals = {}
        for i, ct in link_f_cts.items():
            arc_duals[i] = float(ct.dual_value())
        for i, ct in link_g_cts.items():
            arc_duals[i] = float(ct.dual_value())
    else:
        duals = {fc: None for fc in F_set}
        arc_duals = {}

    ssrc_flow = {
        eqp: sum(g_vals[i] for i in arc_list)
        for eqp, arc_list in ssrc_arcs_by_eqp.items()
    }
    slack_vals = (
        {eqp: float(fleet_slack[eqp].solution_value()) for eqp in ssrc_arcs_by_eqp}
        if soft_fleet_limit
        else {eqp: 0.0 for eqp in ssrc_arcs_by_eqp}
    )

    return {
        "status": {"code": status, "termination": status_map.get(status, str(status))},
        "solve_time_sec": solve_time,
        "y": y_vals,
        "x": x_vals,
        "g": g_vals,
        "u": u_vals,
        "duals": duals,
        "arc_duals": arc_duals,
        "ssrc_flow": ssrc_flow,
        "fleet_slack": slack_vals,
        "objective": float(obj.Value()),
    }


def pairings_feeder(pairings: list, batch_size: int):
    it = iter(pairings)
    while True:
        batch = list(islice(it, batch_size))
        if not batch:
            break
        yield batch


def pricing_step(
    duals: dict[int, float],
    arc_duals: dict[int, float],
    pairings_pool: list[list[dict]],
    pairings_metadata_pool: list[dict],
    compute_pairing_cost_fn,
    flight_codes_in_pairing_fn,
    map_pairing_to_arcs_fn,
    pairing_id_start: int,
    seen_pairings: set,
    top_n: int = 10000,
    obj_cost_multiplier: float = 100.0,
) -> list[dict]:
    cols = []
    next_pid = pairing_id_start

    for pairing, metadata in zip(pairings_pool, pairings_metadata_pool):
        key = pairing_to_key(pairing)
        if key in seen_pairings:
            continue

        cost = compute_pairing_cost_fn(pairing, metadata)
        covered = flight_codes_in_pairing_fn(pairing)
        arc_set = map_pairing_to_arcs_fn(pairing)
        dual_sum = sum((duals.get(fc) or 0.0) for fc in covered) - sum(
            (arc_duals.get(a) or 0.0) for a in arc_set
        )
        red_cost = (cost * obj_cost_multiplier) - dual_sum
        if red_cost < -1e-4:
            cols.append({
                "pid": next_pid,
                "pairing": pairing,
                "metadata": metadata,
                "cost": cost,
                "dual_sum": dual_sum,
                "reduced_cost": red_cost,
                "covered": covered,
                "arc_set": arc_set,
            })
            seen_pairings.add(key)
            next_pid += 1

    cols.sort(key=lambda c: c["reduced_cost"])
    return cols[:top_n]


def column_generation_loop(
    arcs: list[dict],
    nodes: list[tuple],
    initial_pairings: list[list[dict]],
    initial_pairings_metadata: list[dict],
    pairings_batch_generator,
    pairings_metadata_batch_generator,
    compute_pairing_cost_fn,
    flight_codes_in_pairing_fn,
    duty_limits: dict,
    flight_id_to_dict: dict,
    SSRC_ID: dict[str, int],
    SSNK_ID: dict[str, int],
    subtype_avail: dict[str, int],
    cost_config: dict,
    cost_mode: str = "manday_outstation_perdiem",
    grounded_aircraft_arcs: dict | None = None,
    max_iters: int = 50,
    top_n: int = 10000,
    verbose: bool = True,
) -> dict:
    node_in_arcs, node_out_arcs = build_node_incidence(arcs)
    flight_id_to_arc_indices = build_arc_indices(arcs)

    pairings_filtered = list(initial_pairings)
    pairings_metadata_filtered = list(initial_pairings_metadata)

    pairing_to_arcs, pairing_costs, pairing_breakdowns = prepare_rmp_data(
        arcs,
        node_out_arcs,
        pairings_filtered,
        pairings_metadata_filtered,
        duty_limits,
        flight_id_to_dict,
        cost_config,
        cost_mode=cost_mode,
    )

    pairing_objects = {i: p for i, p in enumerate(pairings_filtered)}
    pairing_metadata_objects = {i: m for i, m in enumerate(pairings_metadata_filtered)}
    pairing_id_to_flights = {pid: pairing_objects[pid] for pid in pairing_objects}
    pairing_to_arcs_local = {pid: set(v) for pid, v in pairing_to_arcs.items()}
    pairing_costs_local = dict(pairing_costs)

    next_pid = max(pairing_objects.keys(), default=-1) + 1
    seen_pairings = {pairing_to_key(p) for p in pairings_filtered}
    all_arcs_in_model = sorted(set().union(*pairing_to_arcs_local.values())) if pairing_to_arcs_local else []

    history = []

    for it in range(1, max_iters + 1):
        lp_res = build_and_solve_rmp(
            arcs=arcs,
            nodes=nodes,
            node_in_arcs=node_in_arcs,
            node_out_arcs=node_out_arcs,
            pairing_to_arcs=pairing_to_arcs_local,
            pairing_costs=pairing_costs_local,
            pairing_id_to_flights=pairing_id_to_flights,
            SSRC_ID=SSRC_ID,
            SSNK_ID=SSNK_ID,
            subtype_avail=subtype_avail,
            cost_config=cost_config,
            grounded_aircraft_arcs=grounded_aircraft_arcs,
            mip=False,
        )
        duals = lp_res["duals"]
        arc_duals = lp_res["arc_duals"]
        active_y = sum(1 for v in lp_res["y"].values() if v > 1e-6)
        uncov_lp = sum(1 for v in lp_res["u"].values() if v > 1e-6)

        history.append({
            "iteration": it,
            "lp_objective": lp_res["objective"],
            "num_pairings": len(pairing_to_arcs_local),
            "num_arcs": len(all_arcs_in_model),
            "active_fractional_y": active_y,
            "uncovered_lp": uncov_lp,
            "solve_time_sec": lp_res["solve_time_sec"],
        })

        if verbose:
            print(
                f"[CG Iter {it}] Pairings={len(pairing_to_arcs_local)} | "
                f"LP Obj={lp_res['objective']:,.2f} | Active y>0={active_y} | "
                f"Uncovered={uncov_lp} | Time={lp_res['solve_time_sec']:.2f}s"
            )

        try:
            pairings_batch = next(pairings_batch_generator)
            pairings_metadata_batch = next(pairings_metadata_batch_generator)
        except StopIteration:
            if verbose:
                print("[CG] Candidate batch generator exhausted; proceeding to final MIP solve.")
            break

        new_cols = pricing_step(
            duals=duals,
            arc_duals=arc_duals,
            pairings_pool=pairings_batch,
            pairings_metadata_pool=pairings_metadata_batch,
            compute_pairing_cost_fn=compute_pairing_cost_fn,
            flight_codes_in_pairing_fn=flight_codes_in_pairing_fn,
            map_pairing_to_arcs_fn=lambda p: map_pairing_to_arcs(
                p, flight_id_to_arc_indices, arcs, node_out_arcs
            ),
            pairing_id_start=next_pid,
            seen_pairings=seen_pairings,
            top_n=top_n,
        )

        if verbose:
            print(f"[CG Iter {it}] Pricing added {len(new_cols)} improving columns.")

        if not new_cols:
            continue

        for col in new_cols:
            pid = col["pid"]
            pairing = col["pairing"]
            pairing_to_arcs_local[pid] = col["arc_set"]
            pairing_costs_local[pid] = col["cost"]
            pairing_objects[pid] = pairing
            pairing_metadata_objects[pid] = col["metadata"]
            pairing_id_to_flights[pid] = pairing
            _, b = compute_pairing_cost(
                pairing=pairing,
                pairing_metadata=col["metadata"],
                duty_limits=duty_limits,
                flight_id_to_dict=flight_id_to_dict,
                config=cost_config,
                pairing_id=pid,
                cost_mode=cost_mode,
            )
            pairing_breakdowns[pid] = b
            next_pid = max(next_pid, pid + 1)

        all_arcs_in_model = sorted(set().union(*pairing_to_arcs_local.values()))

    final_result = build_and_solve_rmp(
        arcs=arcs,
        nodes=nodes,
        node_in_arcs=node_in_arcs,
        node_out_arcs=node_out_arcs,
        pairing_to_arcs=pairing_to_arcs_local,
        pairing_costs=pairing_costs_local,
        pairing_id_to_flights=pairing_id_to_flights,
        SSRC_ID=SSRC_ID,
        SSNK_ID=SSNK_ID,
        subtype_avail=subtype_avail,
        cost_config=cost_config,
        grounded_aircraft_arcs=grounded_aircraft_arcs,
        mip=True,
    )

    selected_pairings = [p for p, v in final_result["y"].items() if v > 0.5]
    history.append({
        "iteration": "final_mip",
        "objective": final_result["objective"],
        "num_pairings": len(pairing_to_arcs_local),
        "num_arcs": len(all_arcs_in_model),
        "selected_pairings_final": len(selected_pairings),
        "selected_pairings": selected_pairings,
        "solve_time_sec": final_result["solve_time_sec"],
    })

    if verbose:
        print(
            f"[Final MIP] Status={final_result['status']['termination']} | "
            f"Objective={final_result['objective']:,.2f} | "
            f"Selected Pairings={len(selected_pairings)} | "
            f"Uncovered Flights={sum(1 for v in final_result['u'].values() if v > 0.5)} | "
            f"Aircraft Used={final_result['ssrc_flow']} | "
            f"Fleet Slack={final_result['fleet_slack']} | "
            f"Time={final_result['solve_time_sec']:.2f}s"
        )

    return {
        "history": history,
        "pairing_objects": pairing_objects,
        "pairing_metadata_objects": pairing_metadata_objects,
        "pairing_breakdowns": pairing_breakdowns,
        "final_result": final_result,
    }


def load_subfleet_320_data(base_dir: Path) -> dict:
    """Load Subfleet 320 schedule flights, generated pairings (including A320 layovers), and cost rules."""
    df_fc = pd.read_csv(base_dir / "outputs" / "flight_coverage.csv")
    df_pl = pd.read_csv(base_dir / "outputs" / "pairing_legs.csv")
    df_pc = pd.read_csv(base_dir / "outputs" / "pairing_candidates.csv")
    cost_df = pd.read_csv(base_dir / "data" / "cost_parameters.csv")
    fdp_df = pd.read_csv(base_dir / "data" / "fdp_rules.csv")
    layover_costs_df = pd.read_excel(base_dir / "data" / "layover_costs.xlsx")

    cost_config = dict(zip(cost_df["parameter"], cost_df["value"]))
    for k, v in cost_config.items():
        if isinstance(v, float) and v.is_integer():
            cost_config[k] = int(v)

    duty_limits = {
        str(row["time_window"]).strip(): [float(row[f"limit{i}"]) for i in range(1, 9)]
        for _, row in fdp_df.iterrows()
    }

    # Exclude flights without resolved MGT
    df_all = df_fc[df_fc["mgt_min"].notna()].copy().reset_index(drop=True)
    df_all["From"] = df_all["from_station"]
    df_all["To"] = df_all["to_station"]
    df_all["Eqp"] = df_all["equipment"]
    df_all["Flt Num"] = df_all["flight_no"]
    df_all["STD"] = pd.to_datetime(df_all["std_sin"])
    df_all["STA"] = pd.to_datetime(df_all["sta_sin"])
    df_all["STD_local"] = pd.to_datetime(df_all["std_local"])
    df_all["STA_local"] = pd.to_datetime(df_all["sta_local"])
    df_all["MGT"] = df_all["mgt_min"]
    df_all["MGT_td"] = pd.to_timedelta(df_all["mgt_min"], unit="m")
    df_all["RT"] = df_all["STA"] + df_all["MGT_td"]
    all_flight_id_to_dict = df_all.set_index("flight_id").to_dict("index")
    for fid, d in all_flight_id_to_dict.items():
        d["flight_id"] = fid

    # Pure Subfleet 320 schedule flights
    df_320 = df_all[df_all["equipment"] == "320"].copy().reset_index(drop=True)
    df_320["flight_code"] = df_320.index + 1

    flight_id_to_dict = df_320.set_index("flight_id").to_dict("index")
    for fid, d in flight_id_to_dict.items():
        d["flight_id"] = fid

    eqp_per_pairing = df_pl.groupby("pairing_id")["equipment"].apply(set)
    pure_320_pids = sorted(eqp_per_pairing[eqp_per_pairing == {"320"}].index)

    pairings_320 = []
    pairings_meta_320 = []
    pc_indexed = df_pc.set_index("pairing_id").to_dict("index")

    for pid_str in pure_320_pids:
        legs_df = df_pl[df_pl["pairing_id"] == pid_str].sort_values("sector_no")
        p_flights = [flight_id_to_dict[fid] for fid in legs_df["flight_id"]]
        pairings_320.append(p_flights)
        meta = dict(pc_indexed[pid_str])
        meta["pairing_id_str"] = pid_str
        meta["pairing_type"] = meta.get("pairing_variant", "single_day")
        pairings_meta_320.append(meta)

    df_all["flight_code"] = df_all.index + 1
    all_flight_id_to_dict = df_all.set_index("flight_id").to_dict("index")
    for fid, d in all_flight_id_to_dict.items():
        d["flight_id"] = fid

    pairings_all = []
    pairings_meta_all = []
    for pid_str, group in df_pl.sort_values(["pairing_id", "sector_no"]).groupby("pairing_id", sort=False):
        if not all(fid in all_flight_id_to_dict for fid in group["flight_id"]):
            continue
        p_flights = [all_flight_id_to_dict[fid] for fid in group["flight_id"]]
        pairings_all.append(p_flights)
        meta = dict(pc_indexed[pid_str])
        meta["pairing_id_str"] = pid_str
        meta["pairing_type"] = meta.get("pairing_variant", "single_day")
        pairings_meta_all.append(meta)

    return {
        "df_all": df_all,
        "all_flight_id_to_dict": all_flight_id_to_dict,
        "df_320": df_320,
        "df_pl": df_pl,
        "df_pc": df_pc,
        "flight_id_to_dict": flight_id_to_dict,
        "pairings_320": pairings_320,
        "pairings_meta_320": pairings_meta_320,
        "pairings_all": pairings_all,
        "pairings_meta_all": pairings_meta_all,
        "cost_config": cost_config,
        "duty_limits": duty_limits,
        "layover_costs_df": layover_costs_df,
    }


if __name__ == "__main__":
    import subprocess, sys
    from collections import Counter

    script_dir = Path(__file__).resolve().parent
    base_dir = script_dir if (script_dir / "data").exists() else Path("work/320_check")
    if not (base_dir / "data").exists():
        base_dir = Path(".")

    if not (base_dir / "outputs" / "pairing_candidates.csv").exists():
        print("Candidate pairings not found in outputs/; running generate_pairings.py first...")
        subprocess.run([sys.executable, str(base_dir / "generate_pairings.py")], check=True)

    data = load_subfleet_320_data(base_dir)
    df_320 = data["df_320"]
    pairings_320 = data["pairings_320"]
    pairings_meta_320 = data["pairings_meta_320"]
    df_all = data["df_all"]
    all_fid_map = data["all_flight_id_to_dict"]
    pairings_all = data["pairings_all"]
    pairings_meta_all = data["pairings_meta_all"]
    cost_config = data["cost_config"]
    duty_limits = data["duty_limits"]
    flight_id_to_dict = data["flight_id_to_dict"]

    # 1. Pure Subfleet 320 Optimization
    BASE_AIRPORTS_320 = {"320": {"SIN"}}
    SUBTYPE_AVAIL_320 = {"320": 5}
    nodes_320, arcs_320, SSRC_320, SSNK_320 = build_tsn(df_320, base_airports_dict=BASE_AIRPORTS_320)
    print(f"Subfleet 320 TSN Built: {len(nodes_320)} nodes, {len(arcs_320)} arcs (FLIGHT={sum(a['type']=='FLIGHT' for a in arcs_320)}, GROUND={sum(a['type']=='GROUND' for a in arcs_320)})")

    print("\n--- 1. Subfleet 320 Optimization (A320 Notional: Man-Day + Outstation + Per Diem + Allowances) ---")
    res_320 = column_generation_loop(
        arcs=arcs_320,
        nodes=nodes_320,
        initial_pairings=list(pairings_320),
        initial_pairings_metadata=list(pairings_meta_320),
        pairings_batch_generator=pairings_feeder(pairings_320, batch_size=10000),
        pairings_metadata_batch_generator=pairings_feeder(pairings_meta_320, batch_size=10000),
        compute_pairing_cost_fn=lambda p, m: compute_pairing_cost(
            p, m, duty_limits, flight_id_to_dict, cost_config, cost_mode="combined"
        )[0],
        flight_codes_in_pairing_fn=lambda p: [f["flight_code"] for f in p],
        duty_limits=duty_limits,
        flight_id_to_dict=flight_id_to_dict,
        SSRC_ID=SSRC_320,
        SSNK_ID=SSNK_320,
        subtype_avail=SUBTYPE_AVAIL_320,
        cost_config=cost_config,
        cost_mode="combined",
        verbose=True,
    )

    sel_320_pids = res_320["history"][-1]["selected_pairings"]
    sel_320_rows = []
    for pid in sel_320_pids:
        b = res_320["pairing_breakdowns"][pid]
        meta = res_320["pairing_metadata_objects"][pid]
        flts = res_320["pairing_objects"][pid]
        sel_320_rows.append({
            "pairing_id": meta.get("pairing_id_str", f"P{pid:07d}"),
            "pairing_type": meta.get("pairing_type", "single_day"),
            "sectors": b["sectors"],
            "duty_count": b["duty_count"],
            "duty_days": b["duty_days"],
            "layover_station": b["layover_station"],
            "start_sin": flts[0]["STD"].strftime("%Y-%m-%d %H:%M"),
            "end_sin": flts[-1]["STA"].strftime("%Y-%m-%d %H:%M"),
            "route": " -> ".join([flts[0]["From"]] + [f["To"] for f in flts]),
            "flight_ids": " | ".join(f["flight_id"] for f in flts),
            "man_day_cost": round(b["man_day_cost"], 2),
            "outstation_total_cost": round(b["outstation_total_cost"], 2),
            "per_diem_cost": round(b["per_diem_cost"], 2),
            "manday_outstation_perdiem_cost": round(b["manday_outstation_perdiem_cost"], 2),
            "total_cost": round(b["total_cost"], 2),
        })
    out_320_csv = base_dir / "outputs" / "selected_pairings_320.csv"
    pd.DataFrame(sel_320_rows).to_csv(out_320_csv, index=False)
    print(f"Saved {len(sel_320_rows)} selected Subfleet 320 pairings to {out_320_csv}")

    # 2. Full A320-Family (320, 32N, 32P, 32Q) Optimization across all ~19.4k pairings (including layovers)
    BASE_AIRPORTS_ALL = {"320": {"SIN"}, "32N": {"SIN"}, "32P": {"SIN"}, "32Q": {"SIN"}}
    SUBTYPE_AVAIL_ALL = {"320": 5, "32N": 8, "32P": 3, "32Q": 15}
    nodes_all, arcs_all, SSRC_ALL, SSNK_ALL = build_tsn(df_all, base_airports_dict=BASE_AIRPORTS_ALL)
    print(f"\nFull A320-Family TSN Built: {len(nodes_all)} nodes, {len(arcs_all)} arcs (Candidate Pool={len(pairings_all):,} pairings)")

    print("--- 2. Full A320-Family Optimization (320/32N/32P/32Q with Single-Day, Multi-Day & Combined Layovers) ---")
    res_all = column_generation_loop(
        arcs=arcs_all,
        nodes=nodes_all,
        initial_pairings=list(pairings_all),
        initial_pairings_metadata=list(pairings_meta_all),
        pairings_batch_generator=pairings_feeder(pairings_all, batch_size=25000),
        pairings_metadata_batch_generator=pairings_feeder(pairings_meta_all, batch_size=25000),
        compute_pairing_cost_fn=lambda p, m: compute_pairing_cost(
            p, m, duty_limits, all_fid_map, cost_config, cost_mode="manday_outstation_perdiem"
        )[0],
        flight_codes_in_pairing_fn=lambda p: [f["flight_code"] for f in p],
        duty_limits=duty_limits,
        flight_id_to_dict=all_fid_map,
        SSRC_ID=SSRC_ALL,
        SSNK_ID=SSNK_ALL,
        subtype_avail=SUBTYPE_AVAIL_ALL,
        cost_config=cost_config,
        cost_mode="manday_outstation_perdiem",
        verbose=True,
    )

    sel_all_pids = res_all["history"][-1]["selected_pairings"]
    variant_counts = Counter(res_all["pairing_metadata_objects"][p]["pairing_type"] for p in sel_all_pids)
    print("Selected A320-Family pairings by variant:", dict(variant_counts))

    sel_all_rows = []
    for pid in sel_all_pids:
        b = res_all["pairing_breakdowns"][pid]
        meta = res_all["pairing_metadata_objects"][pid]
        flts = res_all["pairing_objects"][pid]
        sel_all_rows.append({
            "pairing_id": meta.get("pairing_id_str", f"P{pid:07d}"),
            "pairing_type": meta.get("pairing_type", "single_day"),
            "sectors": b["sectors"],
            "duty_count": b["duty_count"],
            "duty_days": b["duty_days"],
            "layover_station": b["layover_station"],
            "start_sin": flts[0]["STD"].strftime("%Y-%m-%d %H:%M"),
            "end_sin": flts[-1]["STA"].strftime("%Y-%m-%d %H:%M"),
            "route": " -> ".join([flts[0]["From"]] + [f["To"] for f in flts]),
            "flight_ids": " | ".join(f["flight_id"] for f in flts),
            "man_day_cost": round(b["man_day_cost"], 2),
            "outstation_total_cost": round(b["outstation_total_cost"], 2),
            "per_diem_cost": round(b["per_diem_cost"], 2),
            "manday_outstation_perdiem_cost": round(b["manday_outstation_perdiem_cost"], 2),
            "total_cost": round(b["total_cost"], 2),
        })
    out_all_csv = base_dir / "outputs" / "selected_pairings_a320_family.csv"
    pd.DataFrame(sel_all_rows).to_csv(out_all_csv, index=False)
    print(f"Saved {len(sel_all_rows)} selected Full A320-Family pairings to {out_all_csv}")

    from build_unified_excel import build_unified_workbook
    build_unified_workbook(base_dir)
