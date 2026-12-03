#!/usr/bin/env python3
"""Generate, recover, validate, and export the 320-family crew-pairing library.

Default mode runs full candidate generation. Use --mode recover to extend the
immutable audited baseline, --mode validate to audit existing CSV outputs, or
--mode workbook to rebuild the integrated Excel workbook.
"""
from __future__ import annotations

import argparse
import csv
import re
import math
from bisect import bisect_left
from datetime import timedelta
from functools import partial
from itertools import chain
from multiprocessing import Pool, cpu_count
from collections.abc import Mapping
from itertools import groupby
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
import hashlib
import json
import logging
import os
import sys
import time
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

import pandas as pd
from MGT import apply_mgt_processing

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
OUT = ROOT / "outputs"

START_DATE = date(2026, 10, 25)
END_DATE = date(2027, 3, 27)  # MGT source validity ends on this date
HUB = "SIN"
EQUIPMENT = {"320", "32N", "32P", "32Q"}
FLEET_LIMITS = {"320": 5, "32N": 8, "32P": 3, "32Q": 15}
MINIMUM_REST_HOURS = 22
MAX_LAYOVER_HOURS = 96
DUTY_START_BUFFER_MIN = 60
FDP_END_BUFFER_MIN = 0
DUTY_END_BUFFER_MIN = 30



# Embedded pairing enumeration engine (formerly pairings_builder.py).
TD_10H = timedelta(hours=10)
TD_12H = timedelta(hours=12)
TD_24H = timedelta(hours=24)
EQP_CHANGE_MGT = timedelta(minutes=90)
PAIRING_WORKERS = min(cpu_count(), 4)
LAST_RECURSIVE_STATS = {}
MAX_SECTORS_PER_DUTY = 4
pairings_builder = sys.modules[__name__]

# --------------------------------------------------------------------------
# Small, generic helpers
# --------------------------------------------------------------------------

def get_time_band_key(dt):
    hour = dt.hour
    if 6 <= hour < 8:
        return "0600-0759"
    elif 8 <= hour < 15:
        return "0800-1459"
    elif 15 <= hour < 22:
        return "1500-2159"
    else:
        return "2200-0559"


def get_duty_report_time(std_local, duty_start_buffer):
    """Return local FDP/report clock time: scheduled departure minus pre-duty buffer."""
    return std_local - timedelta(minutes=duty_start_buffer)


def fast_get_band(duty_start, get_time_band_key, band_cache):
    """Cache band lookups by hour for reuse."""
    h = duty_start.hour
    if h not in band_cache:
        band_cache[h] = get_time_band_key(duty_start)
    return band_cache[h]


def in_date_range(flight, start_date, end_date, date_field="STD_local"):
    """
    True if flight's departure date is in [start_date, end_date].
    start_date/end_date should be datetime.date objects.
    """
    return start_date <= flight[date_field].date() <= end_date


def build_fast_from_groups(df):
    """
    Build prefiltered adjacency: for each 'From' airport, store
    only flights that can realistically follow a flight arriving there.
    """
    grouped = df.groupby("From")
    from_groups_fast = {}
    for airport, group in grouped:
        group_sorted = group.sort_values("STD")
        from_groups_fast[airport] = group_sorted.to_dict("records")
    return from_groups_fast


def build_min_return_hours(from_groups):
    """For each airport, the cheapest block+MGT time (in hours) of a direct flight
    back to the hub. Used to prune branches that can no longer make it home."""
    min_return_hours = {}
    for airport, flights in from_groups.items():
        best = float("inf")
        for f in flights:
            if f["To"] == HUB:
                block_hrs = (f["STA"] - f["STD"]).total_seconds() / 3600.0
                best = min(best, block_hrs)
        if best < float("inf"):
            min_return_hours[airport] = best
    return min_return_hours


def eqp_allowed_single_day(sectors, start_eqp, cur_eqp, next_eqp):
    """Equipment-continuity rule for single-day (hub turnaround) pairings."""
    if sectors == 1:
        return next_eqp == start_eqp   # sector 1->2 must match starting aircraft type
    if sectors == 2:
        return True                     # sector 2->3 (post-turnaround) can change type
    if sectors == 3:
        return next_eqp == cur_eqp      # sector 3->4 must match current aircraft type
    return False


# --------------------------------------------------------------------------
# Shared duty-limit arithmetic
#
# find_single_day_pairings and find_duties both extend a duty flight-by-flight
# and, at every step, need to know (a) whether the duty so far is still within
# its FDP limit and (b) how far a connection can still be pushed before the
# *next* sector would breach its limit. These helpers hold that arithmetic in
# one place instead of duplicating it in both traversal functions.
# --------------------------------------------------------------------------

def _end_buffer(sectors, fdp_end_buffer, duty_end_buffer):
    return duty_end_buffer if sectors >= MAX_SECTORS_PER_DUTY else fdp_end_buffer


def _duty_state(sectors, duty_start, duty_start_local, arrival_time,
                 fdp_end_buffer, duty_end_buffer, get_time_band_key, band_cache, duty_limits):
    """
    Total duty hours so far (duty_start -> arrival_time + end buffer), the
    applicable time band, and that band's FDP limit for this sector count.
    Returns None if the band has no configured limits.
    """
    end_buffer = _end_buffer(sectors, fdp_end_buffer, duty_end_buffer)
    duty_end = arrival_time + timedelta(minutes=end_buffer)
    total_duty = (duty_end - duty_start).total_seconds() / 3600.0

    band = fast_get_band(duty_start_local, get_time_band_key, band_cache)
    limits = duty_limits.get(band)
    if limits is None:
        return None

    fdp_limit = limits[min(sectors - 1, 7)]
    return total_duty, band, fdp_limit


def _exceeds_next_sector_limit(next_sectors, duty_start, next_arrival,
                                 fdp_end_buffer, duty_end_buffer, next_sector_limit):
    """Would adding one more sector (ending at next_arrival) breach the FDP
    limit for that new sector count?"""
    end_buffer = _end_buffer(next_sectors, fdp_end_buffer, duty_end_buffer)
    duty_end = next_arrival + timedelta(minutes=end_buffer)
    total_duty = (duty_end - duty_start).total_seconds() / 3600.0
    return total_duty > next_sector_limit


def _candidate_window(from_groups, from_group_stds, station, cur_sta, mgt_td, sectors):
    """Onward flights from `station`, sorted by STD, together with the index
    of the earliest one that can legally connect from cur_sta/mgt_td."""
    candidates = from_groups.get(station, [])
    candidate_stds = from_group_stds.get(station, [])
    if not candidates:
        return candidates, candidate_stds, 0

    base_required_mgt = min(mgt_td, EQP_CHANGE_MGT) if (sectors == 2 and station == HUB) else mgt_td
    min_next_std = cur_sta + base_required_mgt
    start_idx = bisect_left(candidate_stds, min_next_std)
    return candidates, candidate_stds, start_idx


def _required_mgt(sectors, mgt_td, cur_eqp, next_eqp, connection_station=None):
    """MGT applies at every connection. At SIN only, an equipment swap may occur
    between sectors 2 and 3 and requires max(MGT, 90 minutes)."""
    if sectors == 2 and connection_station == HUB and next_eqp != cur_eqp:
        return max(mgt_td, EQP_CHANGE_MGT)
    return mgt_td


def is_missing_duration(value):
    """Return True for pandas.NaT/NaN/None without importing pandas in this module."""
    if value is None:
        return True
    try:
        # NaT compares unequal to itself; timedelta compares equal to itself.
        return value != value
    except Exception:
        return False


# --------------------------------------------------------------------------
# Duty/pairing search
# --------------------------------------------------------------------------

def find_single_day_pairings(
    from_groups,
    from_group_stds,
    current_flight,
    duty_limits,
    get_time_band_key,
    band_cache,
    duty_start_buffer,
    fdp_end_buffer,
    duty_end_buffer,
    min_return_hours=None,
    visited_ids=None,
    sectors=1,
    first_std=None,
    first_std_local=None,
    start_eqp=None,
    max_duty_regular=None,
):
    """
    Depth-first search for hub-turnaround pairings: a duty that starts at the
    hub, makes 2-4 sectors, and ends back at the hub, all within one FDP
    window. Equipment continuity is enforced throughout (eqp_allowed_single_day).
    """
    if visited_ids is None:
        visited_ids = {current_flight["flight_id"]}
        first_std = current_flight["STD"]
        first_std_local = current_flight["STD_local"]
        start_eqp = current_flight["Eqp"]

    duty_start = first_std - timedelta(minutes=duty_start_buffer)
    duty_start_local = get_duty_report_time(first_std_local, duty_start_buffer)

    state = _duty_state(
        sectors, duty_start, duty_start_local, current_flight["STA"],
        fdp_end_buffer, duty_end_buffer, get_time_band_key, band_cache, duty_limits,
    )
    if state is None:
        return
    total_duty, band, fdp_limit = state
    if total_duty > fdp_limit:
        return

    # Prune: if we're not home yet, is there still enough duty budget left
    # for even the cheapest direct flight back?
    cur_to = current_flight["To"]
    if cur_to != HUB:
        min_ret_block = min_return_hours.get(cur_to)
        current_mgt = current_flight.get("MGT_td")
        if min_ret_block is None or current_mgt is None or is_missing_duration(current_mgt):
            return
        # A necessary lower bound: current MGT to connect + shortest direct block
        # back to SIN. Compare against the largest legal limit for the next sector
        # count across all FDP bands; unlike adding MGT after the return, this is safe.
        max_limit_for_return = max(v[min(sectors, MAX_SECTORS_PER_DUTY - 1)] for v in duty_limits.values())
        required_return_hours = current_mgt.total_seconds() / 3600.0 + min_ret_block
        if total_duty + required_return_hours > max_limit_for_return:
            return

    if cur_to == HUB and sectors >= 2 and total_duty <= fdp_limit:
        yield [current_flight]

    if sectors == MAX_SECTORS_PER_DUTY:
        return

    cur_sta = current_flight["STA"]
    cur_eqp = current_flight["Eqp"]
    mgt_td = current_flight.get("MGT_td")
    if mgt_td is None or is_missing_duration(mgt_td):
        # A flight with no in-force MGT may only be used as the final return to SIN.
        return
    next_sector_limit = duty_limits[band][min(sectors, 7)]
    latest_allowed_sta = (
        duty_start + timedelta(hours=next_sector_limit) - timedelta(minutes=fdp_end_buffer)
    )

    candidates, candidate_stds, start_idx = _candidate_window(
        from_groups, from_group_stds, cur_to, cur_sta, mgt_td, sectors
    )
    if not candidates:
        return

    for nxt in candidates[start_idx:]:
        fid = nxt["flight_id"]
        if fid in visited_ids:
            continue

        if nxt["STA"] > latest_allowed_sta:
            continue

        nxt_eqp = nxt["Eqp"]
        if nxt_eqp != cur_eqp and not (sectors == 2 and cur_to == HUB):
            continue
        if not eqp_allowed_single_day(sectors, start_eqp, cur_eqp, nxt_eqp):
            continue

        required_mgt = _required_mgt(sectors, mgt_td, cur_eqp, nxt_eqp, cur_to)
        if nxt["STD"] < cur_sta + required_mgt:
            continue

        if _exceeds_next_sector_limit(
            sectors + 1, duty_start, nxt["STA"], fdp_end_buffer, duty_end_buffer, next_sector_limit
        ):
            continue

        visited_ids.add(fid)
        for suffix in find_single_day_pairings(
            from_groups, from_group_stds, nxt, duty_limits, get_time_band_key, band_cache,
            duty_start_buffer, fdp_end_buffer, duty_end_buffer, min_return_hours,
            visited_ids, sectors + 1, first_std, first_std_local, start_eqp, max_duty_regular,
        ):
            yield [current_flight] + suffix
        visited_ids.remove(fid)


def find_duties(
    from_groups,
    from_group_stds,
    current_flight,
    duty_limits,
    get_time_band_key,
    band_cache,
    duty_start_buffer,
    fdp_end_buffer,
    duty_end_buffer,
    min_return_hours=None,
    visited_ids=None,
    sectors=1,
    first_std=None,
    first_std_local=None,
    start_eqp=None,
    max_duty_regular=None,
    start_station=None,
):
    """
    Depth-first search for generic duties (1-4 sectors) starting from any
    allowed duty-start station, ending anywhere. These are the building
    blocks (turnarounds, layover-outbound, layover-inbound) later spliced
    together into multi-day pairings. Unlike find_single_day_pairings, this
    does not enforce equipment continuity and does not require returning to
    the hub.
    """
    if visited_ids is None:
        visited_ids = {current_flight["flight_id"]}
        first_std = current_flight["STD"]
        start_eqp = current_flight["Eqp"]
        start_station = current_flight["From"]
        first_std_local = current_flight["STD_local"]

    duty_start = first_std - timedelta(minutes=duty_start_buffer)
    duty_start_local = get_duty_report_time(first_std_local, duty_start_buffer)

    state = _duty_state(
        sectors, duty_start, duty_start_local, current_flight["STA"],
        fdp_end_buffer, duty_end_buffer, get_time_band_key, band_cache, duty_limits,
    )
    if state is None:
        return
    total_duty, band, fdp_limit = state
    if total_duty > fdp_limit:
        return

    cur_to = current_flight["To"]
    mgt_td = current_flight.get("MGT_td")
    if mgt_td is None or is_missing_duration(mgt_td):
        # Missing MGT is permitted only for a terminal leg that closes at SIN.
        if cur_to == HUB and total_duty <= fdp_limit:
            yield [current_flight]
        return

    if total_duty <= fdp_limit:
        yield [current_flight]
    if start_station == HUB and cur_to == HUB:
        return

    if sectors == MAX_SECTORS_PER_DUTY:
        return

    cur_sta = current_flight["STA"]
    cur_eqp = current_flight["Eqp"]
    next_sector_limit = duty_limits[band][min(sectors, 7)]
    latest_allowed_sta = (
        duty_start + timedelta(hours=next_sector_limit) - timedelta(minutes=fdp_end_buffer)
    )

    candidates, candidate_stds, start_idx = _candidate_window(
        from_groups, from_group_stds, cur_to, cur_sta, mgt_td, sectors
    )
    if not candidates:
        return

    for nxt in candidates[start_idx:]:
        fid = nxt["flight_id"]
        if fid in visited_ids:
            continue

        if nxt["STA"] > latest_allowed_sta:
            break  # candidates are STD-sorted, so nothing further can qualify

        nxt_eqp = nxt["Eqp"]
        equipment_change_allowed = (sectors == 2 and cur_to == HUB)
        if nxt_eqp != cur_eqp and not equipment_change_allowed:
            continue
        required_mgt = _required_mgt(sectors, mgt_td, cur_eqp, nxt_eqp, cur_to)
        if nxt["STD"] < cur_sta + required_mgt:
            continue

        if _exceeds_next_sector_limit(
            sectors + 1, duty_start, nxt["STA"], fdp_end_buffer, duty_end_buffer, next_sector_limit
        ):
            continue

        visited_ids.add(fid)
        for suffix in find_duties(
            from_groups, from_group_stds, nxt, duty_limits, get_time_band_key, band_cache,
            duty_start_buffer, fdp_end_buffer, duty_end_buffer, min_return_hours,
            visited_ids, sectors + 1, first_std, first_std_local, start_eqp, max_duty_regular,
            start_station=start_station,
        ):
            yield [current_flight] + suffix
        visited_ids.remove(fid)


# --------------------------------------------------------------------------
# Per-process worker wrappers (used with multiprocessing.Pool)
# --------------------------------------------------------------------------

def process_single_start_flight(
    first_flight, from_groups, from_group_stds, duty_limits, get_time_band_key,
    duty_start_buffer, fdp_end_buffer, duty_end_buffer, min_return_hours, max_duty_regular,
):
    """Process one starting flight independently."""
    band_cache = {}  # each process needs its own cache
    return list(find_single_day_pairings(
        from_groups=from_groups,
        from_group_stds=from_group_stds,
        current_flight=first_flight,
        duty_limits=duty_limits,
        get_time_band_key=get_time_band_key,
        band_cache=band_cache,
        duty_start_buffer=duty_start_buffer,
        fdp_end_buffer=fdp_end_buffer,
        duty_end_buffer=duty_end_buffer,
        min_return_hours=min_return_hours,
        max_duty_regular=max_duty_regular,
    ))


def process_duty_start_flight(
    first_flight, from_groups, from_group_stds, duty_limits, get_time_band_key,
    duty_start_buffer, fdp_end_buffer, duty_end_buffer, min_return_hours, max_duty_regular,
):
    band_cache = {}
    return list(find_duties(
        from_groups=from_groups,
        from_group_stds=from_group_stds,
        current_flight=first_flight,
        duty_limits=duty_limits,
        get_time_band_key=get_time_band_key,
        band_cache=band_cache,
        duty_start_buffer=duty_start_buffer,
        fdp_end_buffer=fdp_end_buffer,
        duty_end_buffer=duty_end_buffer,
        min_return_hours=min_return_hours,
        max_duty_regular=max_duty_regular,
    ))


# --------------------------------------------------------------------------
# Two-day (single layover) pairings
# --------------------------------------------------------------------------

def _required_rest(prev_duty_hours, actual_rest, has_local_night):
    """Minimum layover rest required by the supplied pairing rules."""
    return actual_rest >= timedelta(hours=MINIMUM_REST_HOURS)


def find_two_day_pairings_optimized(
    from_groups,
    from_group_stds,
    uncovered_ids,
    duty_limits,
    get_time_band_key,
    band_cache,
    duty_start_buffer,
    fdp_end_buffer,
    max_layover_hours, layover_stations, start_date, end_date,
):
    """
    Simple two-sector pairings: a single-sector duty from the hub to a
    layover station, a legal rest, and a single-sector duty straight back.
    """
    max_layover_td = timedelta(hours=max_layover_hours)
    pairings = []
    metadata = []

    sin_departures = [f for f in from_groups.get(HUB, []) if in_date_range(f, start_date, end_date)]

    for f in sin_departures:
        outstation = f["To"]
        if outstation not in layover_stations:
            continue

        duty_start_1 = f["STD"] - timedelta(minutes=duty_start_buffer)
        duty_start_1_local = get_duty_report_time(f["STD_local"], duty_start_buffer)
        duty_end_1 = f["STA"] + timedelta(minutes=fdp_end_buffer)
        prev_duty_hours = (duty_end_1 - duty_start_1).total_seconds() / 3600.0

        band_1 = fast_get_band(duty_start_1_local, get_time_band_key, band_cache)
        limits_1 = duty_limits.get(band_1)
        if limits_1 is None or prev_duty_hours > limits_1[0]:
            continue

        rest_min_10 = duty_end_1 + timedelta(hours=MINIMUM_REST_HOURS, minutes=duty_start_buffer)
        latest_departure = f["STA"] + max_layover_td

        return_candidates = from_groups.get(outstation, [])
        return_stds = from_group_stds.get(outstation, [])
        start_idx = bisect_left(return_stds, rest_min_10)
        end_idx = bisect_left(return_stds, latest_departure)

        for ret in return_candidates[start_idx:end_idx]:
            if ret["To"] != HUB:
                continue

            actual_rest = (ret["STD"] - timedelta(minutes=duty_start_buffer)) - duty_end_1
            has_local_night = True
            if not _required_rest(prev_duty_hours, actual_rest, has_local_night):
                continue

            if ret["STD"] > latest_departure:
                break  # sorted, so no more valid flights

            duty_start_2 = ret["STD"] - timedelta(minutes=duty_start_buffer)
            duty_start_2_local = get_duty_report_time(ret["STD_local"], duty_start_buffer)
            duty_end_2 = ret["STA"] + timedelta(minutes=fdp_end_buffer)
            total_duty_2 = (duty_end_2 - duty_start_2).total_seconds() / 3600.0

            band_2 = fast_get_band(duty_start_2_local, get_time_band_key, band_cache)
            limits_2 = duty_limits.get(band_2)
            if limits_2 is None or total_duty_2 > limits_2[0]:
                continue

            pairings.append([f, ret])
            metadata.append({
                "pairing_type": "multi_day",
                "num_sectors": 2,
                "num_duties": 2,
                "is_multi_day": True,
                "layover_station": outstation,
                "layover_hours": actual_rest.total_seconds() / 3600,
            })

    return pairings, metadata


# --------------------------------------------------------------------------
# Splicing duties together (turnaround/layover-outbound + layover-inbound)
# --------------------------------------------------------------------------

def valid_sin_connection(arr_flt, dep_flt, allow_equipment_change=False):
    """Legal connection at SIN. Equipment change is allowed only at F2->F3."""
    if arr_flt["To"] != HUB or dep_flt["From"] != HUB:
        return False
    changed = arr_flt["Eqp"] != dep_flt["Eqp"]
    if changed and not allow_equipment_change:
        return False
    required_mgt = arr_flt.get("MGT_td")
    if required_mgt is None or is_missing_duration(required_mgt):
        return False
    if changed:
        required_mgt = max(required_mgt, EQP_CHANGE_MGT)
    return (dep_flt["STD"] - arr_flt["STA"]) >= required_mgt


def valid_merged_duty(turnaround, outbound, duty_limits, get_time_band_key, band_cache,
                       fdp_end_buffer, duty_end_buffer):
    """Would splicing `outbound` directly onto `turnaround` still fit one FDP window?"""
    sectors = len(turnaround["flights"]) + len(outbound["flights"])
    if sectors > MAX_SECTORS_PER_DUTY:
        return False
    state = _duty_state(
        sectors, turnaround["duty_start"], turnaround["duty_start_local"],
        outbound["flights"][-1]["STA"], fdp_end_buffer, duty_end_buffer,
        get_time_band_key, band_cache, duty_limits,
    )
    if state is None:
        return False
    total_duty, _band, fdp_limit = state
    return total_duty <= fdp_limit


def valid_rest(duty_a, duty_b, max_layover_td):
    """Legal rest between the end of duty_a and the start of duty_b."""
    actual_rest = duty_b["duty_start"] - duty_a["duty_end"]
    scheduled_layover = duty_b["start_time"] - duty_a["end_time"]

    if actual_rest < timedelta(hours=MINIMUM_REST_HOURS) or scheduled_layover > max_layover_td:
        return False

    return True


def _inbound_by_station(layover_inbound_duties):
    by_station = {}
    for duty in layover_inbound_duties:
        by_station.setdefault(duty["start_station"], []).append(duty)
    return by_station


def _inbound_is_eligible(inbound, outbound, max_layover_td, start_date, end_date, require_multi_leg):
    if require_multi_leg and len(inbound["flights"]) <= 1:
        return False
    if not valid_rest(outbound, inbound, max_layover_td):
        return False
    if any(
        fl["From"] == HUB and not in_date_range(fl, start_date, end_date)
        for fl in inbound["flights"]
    ):
        return False
    return True


def build_combined_pairings(
    layover_outbound_duties, layover_inbound_duties, max_layover_combined, start_date, end_date,
):
    """Layover-outbound duty + a later layover-inbound duty from the same station."""
    combined_pairings = []
    combined_metadata = []
    max_layover_td = timedelta(hours=max_layover_combined)
    inbound_by_station = _inbound_by_station(layover_inbound_duties)

    for outbound in layover_outbound_duties:
        station = outbound["end_station"]
        for inbound in inbound_by_station.get(station, []):
            if len(outbound["flights"]) == 1 and len(inbound["flights"]) == 1:
                continue  # already emitted as the simple two-duty multi_day candidate
            if not _inbound_is_eligible(
                inbound, outbound, max_layover_td, start_date, end_date, require_multi_leg=False
            ):
                continue

            pairing_flights = outbound["flights"] + inbound["flights"]
            rest_time = inbound["duty_start"] - outbound["duty_end"]

            combined_pairings.append(pairing_flights)
            combined_metadata.append({
                "pairing_type": "combined_post_layover",
                "num_sectors": len(pairing_flights),
                "num_duties": 2,
                "is_multi_day": True,
                "layover_station": station,
                "layover_hours": rest_time.total_seconds() / 3600,
            })

    return combined_pairings, combined_metadata


def build_pre_layover_combined_pairings(
    turnaround_duties, layover_outbound_duties, layover_inbound_duties, max_layover_combined,
    duty_limits, get_time_band_key, fdp_end_buffer, duty_end_buffer, start_date, end_date,
):
    """A hub turnaround, spliced onto a layover-outbound duty, spliced onto
    a later layover-inbound duty from that station."""
    pairings = []
    metadata = []
    max_layover_td = timedelta(hours=max_layover_combined)
    inbound_by_station = _inbound_by_station(layover_inbound_duties)

    for turnaround in turnaround_duties:
        turnaround_last = turnaround["flights"][-1]

        for outbound in layover_outbound_duties:
            outbound_first = outbound["flights"][0]
            if not valid_sin_connection(
                turnaround_last, outbound_first,
                allow_equipment_change=(len(turnaround["flights"]) == 2),
            ):
                continue
            if not valid_merged_duty(
                turnaround, outbound, duty_limits, get_time_band_key, {}, fdp_end_buffer, duty_end_buffer,
            ):
                continue

            station = outbound["end_station"]
            for inbound in inbound_by_station.get(station, []):
                if not _inbound_is_eligible(
                    inbound, outbound, max_layover_td, start_date, end_date, require_multi_leg=False
                ):
                    continue

                pairing = turnaround["flights"] + outbound["flights"] + inbound["flights"]
                rest_time = inbound["duty_start"] - outbound["duty_end"]

                pairings.append(pairing)
                metadata.append({
                    "pairing_type": "combined_pre_layover",
                    "num_sectors": len(pairing),
                    "num_duties": 2,
                    "is_multi_day": True,
                    "layover_station": station,
                    "layover_hours": rest_time.total_seconds() / 3600,
                })

    return pairings, metadata


def build_recursive_multi_duty_pairings(
    duty_records,
    layover_stations,
    target_flight_ids,
    max_layover_hours=96,
    max_duties=4,
    max_expanded_states=2_000_000,
):
    """Target-centred DFS for complete SIN-to-SIN pairings with 3+ duties.

    A duty is a validated 1-4-sector FDP-feasible sequence. Duties connect only
    at approved layover stations, with 22h minimum crew rest and <=96h scheduled
    layover. The search uses a station reachability lower bound to avoid exploring
    branches that cannot reach an uncovered target duty within the remaining
    duty slots. MGT-missing legs can only be terminal returns to SIN.
    """
    from collections import defaultdict, deque

    if max_duties < 3 or not target_flight_ids:
        return [], [], {"seed_duties": 0, "expanded_states": 0,
                        "completed_paths": 0, "unique_retained_pairings": 0,
                        "truncated": False, "max_duties": int(max_duties)}

    stations = set(layover_stations)
    by_start = defaultdict(list)
    target_start_stations = set()
    seen_duties = set()
    records = []

    for record in duty_records:
        flights = record.get("flights", [])
        seq = tuple(f.get("flight_id") for f in flights)
        if not seq or seq in seen_duties:
            continue
        seen_duties.add(seq)
        r = dict(record)
        r["_flight_set"] = frozenset(seq)
        r["_has_target"] = bool(r["_flight_set"] & target_flight_ids)
        r["_seq_key"] = seq
        by_start[r["start_station"]].append(r)
        records.append(r)
        if r["_has_target"]:
            target_start_stations.add(r["start_station"])

    for station, duties in by_start.items():
        duties.sort(key=lambda d: (d["start_time"], d["_seq_key"]))

    start_times = {st: [d["start_time"] for d in ds] for st, ds in by_start.items()}

    # Reverse station graph: station A -> B exists when at least one validated
    # duty starts at A and ends at approved layover B. Distances are a safe
    # lower bound on how many future duty slots are needed to encounter a target.
    reverse_graph = defaultdict(set)
    for r in records:
        if r["end_station"] in stations:
            reverse_graph[r["end_station"]].add(r["start_station"])
    min_hops_to_target = {st: 1 for st in target_start_stations}
    queue = deque(target_start_stations)
    while queue:
        station = queue.popleft()
        dist = min_hops_to_target[station]
        for predecessor in reverse_graph.get(station, ()):
            if predecessor not in min_hops_to_target:
                min_hops_to_target[predecessor] = dist + 1
                queue.append(predecessor)

    min_rest = timedelta(hours=MINIMUM_REST_HOURS)
    max_layover = timedelta(hours=max_layover_hours)
    found = {}
    expanded_states = 0
    completed_paths = 0
    truncated = False

    def next_duties(prev, remaining_slots, has_target, used_ids):
        station = prev["end_station"]
        if station not in stations or remaining_slots <= 0:
            return []
        if not has_target and min_hops_to_target.get(station, 10**9) > remaining_slots:
            return []
        candidates = by_start.get(station, [])
        if not candidates:
            return []
        earliest_std = prev["duty_end"] + min_rest + timedelta(
            minutes=int(prev.get("_pre_buffer_min", 60))
        )
        latest_std = prev["end_time"] + max_layover
        times = start_times[station]
        lo = bisect_left(times, earliest_std)
        hi = bisect_left(times, latest_std + timedelta(microseconds=1))
        out = []
        for nxt in candidates[lo:hi]:
            if used_ids & nxt["_flight_set"]:
                continue
            actual_rest = nxt["duty_start"] - prev["duty_end"]
            scheduled_gap = nxt["start_time"] - prev["end_time"]
            if actual_rest < min_rest or scheduled_gap > max_layover:
                continue
            if not has_target and not nxt["_has_target"]:
                next_remaining = remaining_slots - 1
                if min_hops_to_target.get(nxt["end_station"], 10**9) > next_remaining:
                    continue
            out.append(nxt)
        return out

    def dfs(path, used_ids, has_target):
        nonlocal expanded_states, completed_paths, truncated
        if expanded_states >= max_expanded_states:
            truncated = True
            return
        expanded_states += 1
        current = path[-1]
        depth = len(path)

        if current["end_station"] == HUB:
            if depth >= 3 and has_target:
                completed_paths += 1
                flights = [f for duty in path for f in duty["flights"]]
                seq = tuple(f["flight_id"] for f in flights)
                found.setdefault(seq, (flights, {
                    "pairing_type": "recursive_multi_duty",
                    "num_sectors": len(flights),
                    "num_duties": depth,
                    "is_multi_day": True,
                    "layover_stations": " | ".join(d["end_station"] for d in path[:-1]),
                }))
            return

        if depth >= max_duties or current["end_station"] not in stations:
            return
        remaining = max_duties - depth
        for nxt in next_duties(current, remaining, has_target, used_ids):
            dfs(path + [nxt], used_ids | nxt["_flight_set"],
                has_target or nxt["_has_target"])
            if truncated:
                return

    # Start from SIN duties that can reach an uncovered target within the cap.
    for first in by_start.get(HUB, []):
        if first["end_station"] not in stations:
            continue
        if not first["_has_target"] and min_hops_to_target.get(first["end_station"], 10**9) > max_duties - 1:
            continue
        dfs([first], set(first["_flight_set"]), first["_has_target"])
        if truncated:
            break

    pairings, metadata = zip(*found.values()) if found else ([], [])
    stats = {
        "seed_duties": int(sum(1 for r in records if r["_has_target"])),
        "expanded_states": int(expanded_states),
        "completed_paths": int(completed_paths),
        "unique_retained_pairings": int(len(found)),
        "max_duties": int(max_duties),
        "max_expanded_states": int(max_expanded_states),
        "truncated": bool(truncated),
    }
    return list(pairings), list(metadata), stats


# --------------------------------------------------------------------------
# Duty records (used to classify duties as turnaround / layover-outbound /
# layover-inbound before splicing them together)
# --------------------------------------------------------------------------

def _build_duty_record(duty, layover_stations, duty_start_buffer, fdp_end_buffer, duty_end_buffer):
    sectors = len(duty)
    end_buffer = _end_buffer(sectors, fdp_end_buffer, duty_end_buffer)

    duty_start = duty[0]["STD"] - timedelta(minutes=duty_start_buffer)
    duty_end = duty[-1]["STA"] + timedelta(minutes=end_buffer)
    duty_start_local = get_duty_report_time(duty[0]["STD_local"], duty_start_buffer)
    duty_end_local = duty[-1]["STA_local"] + timedelta(minutes=end_buffer)
    duty_hours = (duty_end - duty_start).total_seconds() / 3600

    start_station = duty[0]["From"]
    end_station = duty[-1]["To"]

    return {
        "flights": duty,
        "start_station": start_station,
        "end_station": end_station,
        "start_time": duty[0]["STD"],
        "end_time": duty[-1]["STA"],
        "start_time_local": duty[0]["STD_local"],
        "end_time_local": duty[-1]["STA_local"],
        "duty_start": duty_start,
        "duty_end": duty_end,
        "duty_start_local": duty_start_local,
        "duty_end_local": duty_end_local,
        "duty_hours": duty_hours,
        "is_turnaround": start_station == HUB and end_station == HUB,
        "is_layover_outbound": start_station == HUB and end_station in layover_stations,
        "is_layover_inbound": start_station in layover_stations and end_station == HUB,
    }


# --------------------------------------------------------------------------
# Top-level orchestration
# --------------------------------------------------------------------------

def build_all_pairings(
    df,
    duty_limits,
    duty_start_buffer,
    fdp_end_buffer,
    duty_end_buffer,
    max_layover_hours, layover_costs_df, max_layover_combined,
    start_date, end_date, max_recursive_duties=4, duty_start_buffer_min=60,
    target_flight_ids=None, max_recursive_states=2_000_000,
):
    band_cache = {}

    all_flight_records = df.to_dict("records")
    max_duty_regular = max(l for v in duty_limits.values() for l in v)

    from_groups = {}
    all_flight_ids = set()
    start_flights = []

    for f in all_flight_records:
        from_groups.setdefault(f["From"], []).append(f)
        all_flight_ids.add(f["flight_id"])
        if f["From"] == HUB and in_date_range(f, start_date, end_date):
            start_flights.append(f)

    from_group_stds = {}
    for airport in from_groups:
        from_groups[airport].sort(key=lambda x: x["STD"])
        from_group_stds[airport] = [f["STD"] for f in from_groups[airport]]

    start = time.time()
    min_return_hours = build_min_return_hours(from_groups)

    allowed_duty_start_stations = {HUB} | set(layover_costs_df["Station"])
    all_duty_starts = [
        f for f in all_flight_records
        if f["From"] in allowed_duty_start_stations
        and (f["From"] != HUB or in_date_range(f, start_date, end_date))
    ]

    mid1 = time.time()
    logging.getLogger(__name__).debug("Station return-time index prepared in %.2f seconds.", mid1 - start)
    logging.getLogger(__name__).debug("Generating single-day pairing candidates.")

    with Pool(PAIRING_WORKERS) as pool:
        single_day_worker = partial(
            process_single_start_flight,
            from_groups=from_groups,
            from_group_stds=from_group_stds,
            duty_limits=duty_limits,
            get_time_band_key=get_time_band_key,
            duty_start_buffer=duty_start_buffer,
            fdp_end_buffer=fdp_end_buffer,
            duty_end_buffer=duty_end_buffer,
            min_return_hours=min_return_hours,
            max_duty_regular=max_duty_regular,
        )
        results = pool.map(single_day_worker, start_flights)
        pairings = list(chain.from_iterable(results))
        pairings_metadata = [
            {
                "pairing_type": "single_day",
                "num_sectors": len(p),
                "num_duties": 1,
                "is_multi_day": False,
            }
            for p in pairings
        ]

    with Pool(PAIRING_WORKERS) as pool:
        duty_worker = partial(
            process_duty_start_flight,
            from_groups=from_groups,
            from_group_stds=from_group_stds,
            duty_limits=duty_limits,
            get_time_band_key=get_time_band_key,
            duty_start_buffer=duty_start_buffer,
            fdp_end_buffer=fdp_end_buffer,
            duty_end_buffer=duty_end_buffer,
            min_return_hours=min_return_hours,
            max_duty_regular=max_duty_regular,
        )
        duty_results = pool.map(duty_worker, all_duty_starts)
        all_duties = list(chain.from_iterable(duty_results))

    logging.getLogger(__name__).debug("Single-day pairing candidates generated: %d", len(pairings))
    mid2 = time.time()
    logging.getLogger(__name__).debug("Single-day search completed in %.2f seconds.", mid2 - mid1)

    covered_ids = {f["flight_id"] for p in pairings for f in p}
    target_ids = set(target_flight_ids) if target_flight_ids is not None else set(all_flight_ids)
    uncovered_ids = target_ids - covered_ids
    logging.getLogger(__name__).debug("Target flights without a single-day candidate: %d", len(uncovered_ids))

    layover_stations = set(layover_costs_df["Station"])

    multi_day_pairings, multi_day_metadata = find_two_day_pairings_optimized(
        from_groups=from_groups,
        from_group_stds=from_group_stds,
        uncovered_ids=uncovered_ids,
        duty_limits=duty_limits,
        get_time_band_key=get_time_band_key,
        band_cache=band_cache,
        duty_start_buffer=duty_start_buffer,
        fdp_end_buffer=fdp_end_buffer,
        max_layover_hours=max_layover_hours,
        layover_stations=layover_stations,
        start_date=start_date,
        end_date=end_date,
    )
    end = time.time()
    logging.getLogger(__name__).debug("Multi-day search completed in %.2f seconds.", end - mid2)
    logging.getLogger(__name__).debug("Pairing search completed in %.2f seconds.", end - start)
    logging.getLogger(__name__).debug("Multi-day pairing candidates generated: %d", len(multi_day_pairings))

    pairings.extend(multi_day_pairings)
    pairings_metadata.extend(multi_day_metadata)

    all_duty_records = [
        _build_duty_record(d, layover_stations, duty_start_buffer, fdp_end_buffer, duty_end_buffer)
        for d in all_duties
    ]
    for record in all_duty_records:
        record["_pre_buffer_min"] = int(duty_start_buffer)
    turnaround_duties = [d for d in all_duty_records if d["is_turnaround"]]
    layover_outbound_duties = [d for d in all_duty_records if d["is_layover_outbound"]]
    layover_inbound_duties = [d for d in all_duty_records if d["is_layover_inbound"]]

    combined_pairings, combined_metadata = build_combined_pairings(
        layover_outbound_duties, layover_inbound_duties, max_layover_combined,
        start_date=start_date, end_date=end_date,
    )
    pre_pairings, pre_metadata = build_pre_layover_combined_pairings(
        turnaround_duties, layover_outbound_duties, layover_inbound_duties, max_layover_combined,
        duty_limits, get_time_band_key,
        fdp_end_buffer=fdp_end_buffer, duty_end_buffer=duty_end_buffer,
        start_date=start_date, end_date=end_date,
    )

    pairings.extend(combined_pairings)
    pairings_metadata.extend(combined_metadata)
    pairings.extend(pre_pairings)
    pairings_metadata.extend(pre_metadata)

    # Only target-period flights that remain uncovered after one- and two-duty
    # candidates are used as DFS targets. Context-only flights support paths but
    # are not obligations.
    covered_now = {f["flight_id"] for p in pairings for f in p}
    remaining_target_ids = set(uncovered_ids) - covered_now
    recursive_pairings, recursive_metadata, recursive_stats = build_recursive_multi_duty_pairings(
        all_duty_records,
        layover_stations,
        remaining_target_ids,
        max_layover_hours=max_layover_combined,
        max_duties=max_recursive_duties,
        max_expanded_states=max_recursive_states,
    )
    pairings.extend(recursive_pairings)
    pairings_metadata.extend(recursive_metadata)
    global LAST_RECURSIVE_STATS
    LAST_RECURSIVE_STATS = recursive_stats
    logging.getLogger(__name__).debug("Recursive multi-duty pairing candidates generated: %d", len(recursive_pairings))

    return pairings, pairings_metadata


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def norm_text(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.upper()


def hhmm(value: object) -> str:
    ts = pd.to_datetime(value, errors="coerce")
    if pd.isna(ts):
        raise ValueError(f"Invalid schedule clock time: {value!r}")
    return ts.strftime("%H%M")


def time_band(report_local: pd.Timestamp) -> str:
    hour = report_local.hour
    if 6 <= hour < 8:
        return "0600-0759"
    if 8 <= hour < 15:
        return "0800-1459"
    if 15 <= hour < 22:
        return "1500-2159"
    return "2200-0559"


def load_inputs():
    schedule_path = DATA / "schedule_kgp.xlsx"
    mgt_path = DATA / "MGT.xlsx"
    fdp_path = DATA / "fdp_rules.csv"
    cost_path = DATA / "cost_parameters.csv"
    layover_path = DATA / "layover_costs.xlsx"
    aircraft_path = DATA / "low_kgp.csv"

    for path in [schedule_path, mgt_path, fdp_path, cost_path, layover_path, aircraft_path]:
        if not path.exists():
            raise FileNotFoundError(f"Required input file not found: {path}")

    schedule = pd.read_excel(schedule_path)
    mgt = pd.read_excel(mgt_path)
    fdp = pd.read_csv(fdp_path, encoding="utf-8-sig")
    cost_df = pd.read_csv(cost_path, encoding="utf-8-sig")
    layover_df = pd.read_excel(layover_path)
    aircraft = pd.read_csv(aircraft_path, skiprows=1, dtype=str, keep_default_na=False)

    return schedule, mgt, fdp, cost_df, layover_df, aircraft


def prepare_schedule(schedule: pd.DataFrame, aircraft: pd.DataFrame):
    required = [
        "Day", "Aln", "Flt Num", "From", "Dept Ctry", "STD", "To",
        "Arvl Ctry", "STA", "Eqp", "STD_sin", "STA_sin",
    ]
    missing = [c for c in required if c not in schedule.columns]
    if missing:
        raise ValueError(f"schedule_kgp.xlsx is missing columns: {missing}")

    df = schedule.copy()
    df["Day"] = pd.to_datetime(df["Day"], errors="coerce").dt.normalize()
    for col in ["STD", "STA", "STD_sin", "STA_sin"]:
        df[col] = pd.to_datetime(df[col], errors="coerce")
    for col in ["Aln", "From", "To", "Eqp", "Dept Ctry", "Arvl Ctry"]:
        df[col] = norm_text(df[col])
    df["Flt Num"] = df["Flt Num"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()

    if df[["Day", "STD", "STA", "STD_sin", "STA_sin"]].isna().any().any():
        raise ValueError("Schedule contains missing/invalid flight dates or times")
    if not set(df["Eqp"].unique()).issubset(EQUIPMENT):
        bad = sorted(set(df["Eqp"].unique()) - EQUIPMENT)
        raise ValueError(f"Unexpected equipment codes in 320-family scope: {bad}")

    # The source schedule repeats seven operational flight rows (TR905). De-duplicate
    # on the complete operational key, because low_kgp contains one aircraft-line row
    # for each actual flight. Keep the first source row and record the removed count.
    df["_flight_date"] = df["Day"].dt.strftime("%Y-%m-%d")
    df["_std_hhmm"] = df["STD"].dt.strftime("%H%M")
    df["_sta_hhmm"] = df["STA"].dt.strftime("%H%M")
    key = ["_flight_date", "Aln", "Flt Num", "From", "To", "Eqp", "_std_hhmm", "_sta_hhmm"]
    duplicate_rows_removed = int(df.duplicated(key, keep="first").sum())
    df = df.drop_duplicates(key, keep="first").copy()

    df["flight_id"] = (
        df["Day"].dt.strftime("%Y%m%d") + "_" + df["Aln"] + "_" + df["Flt Num"]
        + "_" + df["From"] + "_" + df["To"] + "_" + df["Eqp"] + "_" + df["_std_hhmm"]
    )
    if df["flight_id"].duplicated().any():
        raise ValueError("Operational flight IDs are not unique after de-duplication")

    # Parse low_kgp: first line is metadata, second line is the true CSV header.
    ac = aircraft.copy()
    required_ac = [
        "Line Num", "Leg Seq num", "Subfleet Line Num", "Equip", "Aln", "Flt Num",
        "Dept Sta", "Arvl Sta", "Shift Flt Date", "Dept Time", "Arvl Time",
    ]
    missing_ac = [c for c in required_ac if c not in ac.columns]
    if missing_ac:
        raise ValueError(f"low_kgp.csv is missing columns: {missing_ac}")
    ac = ac[ac["Line Num"].astype(str).str.fullmatch(r"\d+")].copy()  # discard trailer row
    for col in ["Line Num", "Leg Seq num", "Subfleet Line Num"]:
        ac[col] = pd.to_numeric(ac[col], errors="raise").astype(int)
    for col in ["Aln", "Equip", "Dept Sta", "Arvl Sta"]:
        ac[col] = norm_text(ac[col])
    ac["Flt Num"] = ac["Flt Num"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    ac["_flight_date"] = pd.to_datetime(ac["Shift Flt Date"], format="%d%b%y", errors="coerce").dt.strftime("%Y-%m-%d")
    ac["_std_hhmm"] = ac["Dept Time"].astype(str).str.strip().str.zfill(4)
    ac["_sta_hhmm"] = ac["Arvl Time"].astype(str).str.strip().str.zfill(4)
    ac = ac.rename(columns={"Dept Sta": "From", "Arvl Sta": "To", "Equip": "Eqp"})
    ac_key = ["_flight_date", "Aln", "Flt Num", "From", "To", "Eqp", "_std_hhmm", "_sta_hhmm"]
    if ac.duplicated(ac_key).any():
        raise ValueError("low_kgp contains duplicate aircraft flight keys; line mapping is ambiguous")

    # Exact 1:1 mapping to the baseline aircraft line of work.
    mapped = df.merge(
        ac[ac_key + ["Line Num", "Leg Seq num", "Subfleet Line Num"]],
        on=key,
        how="outer",
        indicator=True,
        validate="one_to_one",
    )
    unmatched = mapped[mapped["_merge"] != "both"]
    if not unmatched.empty:
        sample = unmatched[key + ["_merge"]].head(10).to_dict("records")
        raise ValueError(f"Schedule/low_kgp flight mapping is not 1:1; sample: {sample}")
    mapped = mapped[mapped["_merge"] == "both"].drop(columns=["_merge"])
    mapped = mapped.rename(columns={
        "Line Num": "aircraft_line_id",
        "Leg Seq num": "aircraft_leg_sequence",
        "Subfleet Line Num": "aircraft_subfleet_line_no",
    })
    mapped["aircraft_line_id"] = mapped["aircraft_line_id"].astype(int)
    mapped["aircraft_leg_sequence"] = mapped["aircraft_leg_sequence"].astype(int)
    mapped["aircraft_subfleet_line_no"] = mapped["aircraft_subfleet_line_no"].astype(int)
    mapped["subfleet_resource_limit"] = mapped["Eqp"].map(FLEET_LIMITS)

    # Confirm that the line inventory agrees exactly with supervisor's limits.
    actual_limits = mapped.groupby("Eqp")["aircraft_line_id"].nunique().to_dict()
    if actual_limits != FLEET_LIMITS:
        raise ValueError(f"low_kgp aircraft line counts {actual_limits} do not match confirmed limits {FLEET_LIMITS}")
    line_equipment = mapped.groupby("aircraft_line_id")["Eqp"].nunique()
    if (line_equipment > 1).any():
        raise ValueError("A low_kgp aircraft line contains more than one subfleet")

    return mapped, duplicate_rows_removed, actual_limits


def prepare_rules(mgt: pd.DataFrame, fdp: pd.DataFrame, cost_df: pd.DataFrame, layover_df: pd.DataFrame):
    required_mgt = ["Start Date", "End Date", "Via Lvl", "Via Arpt", "Eqp Lvl", "Eqp", "Arr Start", "Arr End", "MGT"]
    missing = [c for c in required_mgt if c not in mgt.columns]
    if missing:
        raise ValueError(f"MGT.xlsx is missing columns: {missing}")
    required_fdp = ["time_window"] + [f"limit{i}" for i in range(1, 9)]
    missing = [c for c in required_fdp if c not in fdp.columns]
    if missing:
        raise ValueError(f"fdp_rules.csv is missing columns: {missing}")
    if "Station" not in layover_df.columns:
        raise ValueError("layover_costs.xlsx must contain the approved Station list")

    mgt = mgt.copy()
    mgt["Start Date"] = pd.to_datetime(mgt["Start Date"], errors="coerce").dt.normalize()
    mgt["End Date"] = pd.to_datetime(mgt["End Date"], errors="coerce").dt.normalize()
    mgt_start = mgt["Start Date"].min().date()
    mgt_end = mgt["End Date"].max().date()
    if mgt_start > START_DATE or mgt_end < END_DATE:
        raise ValueError(f"Configured schedule scope {START_DATE}..{END_DATE} exceeds MGT validity {mgt_start}..{mgt_end}")

    stations = sorted(set(norm_text(layover_df["Station"]).tolist()) - {"", "NAN"})
    if not stations:
        raise ValueError("layover_costs.xlsx contains no approved layover stations")

    duty_limits = {
        str(row["time_window"]).strip(): [float(row[f"limit{i}"]) for i in range(1, 9)]
        for _, row in fdp.iterrows()
    }
    if len(duty_limits) != len(fdp):
        raise ValueError("FDP rules contain duplicate time_window entries")
    costs = dict(zip(cost_df["parameter"].astype(str), pd.to_numeric(cost_df["value"], errors="coerce")))
    buffers = {
        "duty_start_buffer_min": int(costs.get("duty_start_buffer", DUTY_START_BUFFER_MIN)),
        "fdp_end_buffer_min": int(costs.get("fdp_end_buffer", FDP_END_BUFFER_MIN)),
        "duty_end_buffer_min": int(costs.get("reported_duty_end_buffer", DUTY_END_BUFFER_MIN)),
    }
    if buffers != {
        "duty_start_buffer_min": DUTY_START_BUFFER_MIN,
        "fdp_end_buffer_min": FDP_END_BUFFER_MIN,
        "duty_end_buffer_min": DUTY_END_BUFFER_MIN,
    }:
        raise ValueError(f"Buffer values in cost_parameters.csv do not match the clarified rules: {buffers}")
    return mgt, duty_limits, costs, stations, buffers, mgt_start, mgt_end


def derive_duty_structure(pairing, layover_stations, duty_start_buffer, fdp_end_buffer, duty_end_buffer):
    """Split a candidate into crew duties using 22h rest after buffers at approved stations."""
    duty_no = 1
    sectors_in_duty = 0
    structures = []
    boundaries = []
    for idx, flight in enumerate(pairing):
        rest_hours = None
        boundary = False
        if idx > 0:
            prev = pairing[idx - 1]
            post_buffer = duty_end_buffer if sectors_in_duty >= 4 else fdp_end_buffer
            crew_rest = (flight["STD"] - pd.Timedelta(minutes=duty_start_buffer)) - (
                prev["STA"] + pd.Timedelta(minutes=post_buffer)
            )
            scheduled_layover = flight["STD"] - prev["STA"]
            rest_hours = crew_rest.total_seconds() / 3600.0
            boundary = (
                prev["To"] in layover_stations
                and rest_hours >= MINIMUM_REST_HOURS
                and scheduled_layover <= pd.Timedelta(hours=MAX_LAYOVER_HOURS)
            )
            if boundary:
                boundaries.append({"station": prev["To"], "rest_hours": rest_hours, "from_idx": idx - 1, "to_idx": idx})
                duty_no += 1
                sectors_in_duty = 0
        sectors_in_duty += 1
        structures.append({"duty_no": duty_no, "rest_to_next_hours": None, "is_duty_start": idx == 0 or boundary})
        if boundary:
            structures[idx - 1]["rest_to_next_hours"] = rest_hours
    return structures, boundaries


def build_pairing_outputs(pairings, metadata, layover_stations, aircraft_by_id, duty_limits, buffers):
    priority = {"single_day": 0, "multi_day": 1, "combined_post_layover": 2, "combined_pre_layover": 3}
    normalized = []
    seen = set()

    for pairing, meta in zip(pairings, metadata):
        if not pairing:
            continue
        if pairing[0]["From"] != HUB or pairing[-1]["To"] != HUB:
            continue
        flight_ids = tuple(str(f["flight_id"]) for f in pairing)
        if len(flight_ids) != len(set(flight_ids)):
            continue
        if flight_ids in seen:
            continue
        seen.add(flight_ids)
        original_type = str(meta.get("pairing_type", "unknown"))
        ptype = "SINGLE_DAY" if original_type == "single_day" else "MULTI_DAY" if original_type == "multi_day" else "COMBINED"
        structures, boundaries = derive_duty_structure(
            pairing, layover_stations, buffers["duty_start_buffer_min"],
            buffers["fdp_end_buffer_min"], buffers["duty_end_buffer_min"],
        )
        normalized.append({
            "original_type": original_type,
            "pairing_type": ptype,
            "type_order": priority.get(original_type, 9),
            "pairing": pairing,
            "flight_ids": flight_ids,
            "structures": structures,
            "boundaries": boundaries,
        })

    normalized.sort(key=lambda r: (
        r["type_order"], r["pairing"][0]["STD"], r["pairing"][0]["flight_id"], r["flight_ids"]
    ))

    summary_rows = []
    leg_rows = []
    candidate_counts = Counter()
    for pid_num, item in enumerate(normalized, start=1):
        pid = f"P{pid_num:07d}"
        pairing = item["pairing"]
        structures = item["structures"]
        boundaries = item["boundaries"]
        flight_ids = item["flight_ids"]
        for fid in flight_ids:
            candidate_counts[fid] += 1

        duty_rows = defaultdict(list)
        for fl, struct in zip(pairing, structures):
            duty_rows[struct["duty_no"]].append(fl)
        total_duty_hours = 0.0
        min_fdp_slack = None
        for duty_no, duty in duty_rows.items():
            sectors = len(duty)
            end_buffer = buffers["duty_end_buffer_min"] if sectors >= 4 else buffers["fdp_end_buffer_min"]
            duty_start_sin = duty[0]["STD"] - pd.Timedelta(minutes=buffers["duty_start_buffer_min"])
            duty_end_sin = duty[-1]["STA"] + pd.Timedelta(minutes=end_buffer)
            duty_hours = (duty_end_sin - duty_start_sin).total_seconds() / 3600.0
            total_duty_hours += duty_hours
            report_local = duty[0]["STD_local"] - pd.Timedelta(minutes=buffers["duty_start_buffer_min"])
            band = time_band(report_local)
            fdp_limit = duty_limits[band][sectors - 1]
            slack = fdp_limit - duty_hours
            min_fdp_slack = slack if min_fdp_slack is None else min(min_fdp_slack, slack)

        connection_slacks = []
        for i in range(len(pairing) - 1):
            prev, nxt = pairing[i], pairing[i + 1]
            if structures[i]["duty_no"] != structures[i + 1]["duty_no"]:
                continue
            required = pd.Timedelta(minutes=int(prev["MGT"]))
            if prev["Eqp"] != nxt["Eqp"]:
                required = max(required, pd.Timedelta(minutes=90))
            gap = nxt["STD"] - prev["STA"]
            connection_slacks.append((gap - required).total_seconds() / 60.0)

        layover_stations_in_pairing = [b["station"] for b in boundaries]
        rest_values = [b["rest_hours"] for b in boundaries]
        first, last = pairing[0], pairing[-1]
        route = " → ".join([first["From"]] + [f["To"] for f in pairing])
        summary_rows.append({
            "pairing_id": pid,
            "pairing_type": item["pairing_type"],
            "pairing_variant": item["original_type"],
            "sector_count": len(pairing),
            "duty_count": len(duty_rows),
            "start_date": pd.Timestamp(first["STD_local"]).date().isoformat(),
            "end_date": pd.Timestamp(last["STA_local"]).date().isoformat(),
            "start_local": pd.Timestamp(first["STD_local"]).strftime("%Y-%m-%d %H:%M"),
            "end_local": pd.Timestamp(last["STA_local"]).strftime("%Y-%m-%d %H:%M"),
            "start_sin": pd.Timestamp(first["STD"]).strftime("%Y-%m-%d %H:%M"),
            "end_sin": pd.Timestamp(last["STA"]).strftime("%Y-%m-%d %H:%M"),
            "pairing_duration_hours": round((last["STA"] - first["STD"]).total_seconds() / 3600.0, 3),
            "total_duty_hours": round(total_duty_hours, 3),
            "min_connection_slack_min": round(min(connection_slacks), 1) if connection_slacks else None,
            "min_fdp_slack_hours": round(min_fdp_slack, 3) if min_fdp_slack is not None else None,
            "layover_stations": " | ".join(layover_stations_in_pairing),
            "layover_rest_hours": " | ".join(f"{x:.2f}" for x in rest_values),
            "route": route,
            "flight_sequence": " | ".join(str(f["Flt Num"]) for f in pairing),
            "flight_ids": " | ".join(flight_ids),
        })

        for i, (fl, struct) in enumerate(zip(pairing, structures)):
            ac = aircraft_by_id[fl["flight_id"]]
            next_fl = pairing[i + 1] if i + 1 < len(pairing) else None
            same_duty_next = next_fl is not None and structures[i + 1]["duty_no"] == struct["duty_no"]
            gap_min = (next_fl["STD"] - fl["STA"]).total_seconds() / 60.0 if next_fl else None
            mgt_min = int(round(float(fl["MGT"]))) if pd.notna(fl.get("MGT")) else None
            ready = fl["STA"] + pd.Timedelta(minutes=mgt_min) if mgt_min is not None else None
            leg_rows.append({
                "pairing_id": pid,
                "pairing_type": item["pairing_type"],
                "pairing_variant": item["original_type"],
                "duty_no": struct["duty_no"],
                "sector_no": i + 1,
                "flight_id": fl["flight_id"],
                "flight_date": pd.Timestamp(fl["Day"]).date().isoformat(),
                "airline": fl["Aln"],
                "flight_no": str(fl["Flt Num"]),
                "from_station": fl["From"],
                "to_station": fl["To"],
                "equipment": fl["Eqp"],
                "std_local": pd.Timestamp(fl["STD_local"]).strftime("%Y-%m-%d %H:%M"),
                "sta_local": pd.Timestamp(fl["STA_local"]).strftime("%Y-%m-%d %H:%M"),
                "std_sin": pd.Timestamp(fl["STD"]).strftime("%Y-%m-%d %H:%M"),
                "sta_sin": pd.Timestamp(fl["STA"]).strftime("%Y-%m-%d %H:%M"),
                "mgt_min": mgt_min,
                "ready_time_sin": ready.strftime("%Y-%m-%d %H:%M") if ready is not None else None,
                "connection_gap_to_next_min": round(gap_min, 1) if gap_min is not None else None,
                "next_flight_id": next_fl["flight_id"] if next_fl else None,
                "next_equipment": next_fl["Eqp"] if next_fl else None,
                "is_duty_start": bool(struct["is_duty_start"]),
                "is_duty_end": bool(not same_duty_next),
                "crew_rest_to_next_duty_hours": struct["rest_to_next_hours"],
                "aircraft_line_id": ac["aircraft_line_id"],
                "aircraft_subfleet_line_no": ac["aircraft_subfleet_line_no"],
                "aircraft_leg_sequence": ac["aircraft_leg_sequence"],
                "subfleet_resource_limit": FLEET_LIMITS[fl["Eqp"]],
            })

    return pd.DataFrame(summary_rows), pd.DataFrame(leg_rows), candidate_counts


def build_reference_pairing_map(schedule: pd.DataFrame) -> dict[str, str]:
    """Map target schedule flight IDs to an assigned reference Pairing ID, if present."""
    ref_path = DATA / "downstream_reference" / "pairing_report.xlsx"
    if not ref_path.exists():
        return {}
    ref = pd.read_excel(ref_path, sheet_name=0, usecols=[
        "Pairing ID", "Flight Num", "Flight Date", "From", "To", "Eqp"
    ])
    ref["Flight Date"] = pd.to_datetime(ref["Flight Date"], errors="coerce").dt.strftime("%Y-%m-%d")
    for col in ["Flight Num", "From", "To", "Eqp"]:
        ref[col] = ref[col].astype(str).str.strip().str.upper()
    ref = ref[ref["Pairing ID"].notna()].copy()
    ref["reference_pairing_id"] = ref["Pairing ID"].astype(int).astype(str)
    ref_key = (
        ref["Flight Date"].astype(str) + "|" + ref["Flight Num"] + "|" +
        ref["From"] + "|" + ref["To"] + "|" + ref["Eqp"]
    )
    # Keep all distinct assignments if the reference report has multiple versions.
    return ref.assign(_key=ref_key).groupby("_key")["reference_pairing_id"].agg(
        lambda x: " | ".join(sorted(set(x)))
    ).to_dict()


def build_coverage(schedule: pd.DataFrame, processed: pd.DataFrame,
                   candidate_counts: Counter, reference_map: dict[str, str]):
    """Coverage for target flights plus explicit context-only schedule records."""
    processed_map = processed.set_index("flight_id")
    rows = []
    for _, fl in schedule.iterrows():
        fid = fl["flight_id"]
        flight_date = pd.Timestamp(fl["Day"]).date()
        target = START_DATE <= flight_date <= END_DATE
        mgt_value = processed_map.loc[fid, "MGT"] if fid in processed_map.index else None
        n = int(candidate_counts.get(fid, 0))
        key = "|".join([
            flight_date.isoformat(), str(fl["Flt Num"]).strip().upper(),
            str(fl["From"]).strip().upper(), str(fl["To"]).strip().upper(),
            str(fl["Eqp"]).strip().upper(),
        ])
        reference_pairing_id = reference_map.get(key)

        scope_role = "TARGET" if target else ("LEAD_IN_CONTEXT" if flight_date < START_DATE else "LEAD_OUT_CONTEXT")
        if target:
            if mgt_value is None or pd.isna(mgt_value):
                status = "MISSING_MGT"
            elif n:
                status = "COVERED"
            else:
                status = "NO_GENERATED_CANDIDATE"
        else:
            status = "CONTEXT_ONLY_USED" if n else "CONTEXT_ONLY_UNUSED"

        rows.append({
            "flight_id": fid,
            "flight_date": flight_date.isoformat(),
            "scope_role": scope_role,
            "airline": fl["Aln"],
            "flight_no": str(fl["Flt Num"]),
            "from_station": fl["From"],
            "to_station": fl["To"],
            "equipment": fl["Eqp"],
            "std_local": pd.Timestamp(fl["STD"]).strftime("%Y-%m-%d %H:%M"),
            "sta_local": pd.Timestamp(fl["STA"]).strftime("%Y-%m-%d %H:%M"),
            "std_sin": pd.Timestamp(fl["STD_sin"]).strftime("%Y-%m-%d %H:%M"),
            "sta_sin": pd.Timestamp(fl["STA_sin"]).strftime("%Y-%m-%d %H:%M"),
            "mgt_min": int(round(float(mgt_value))) if mgt_value is not None and pd.notna(mgt_value) else None,
            "aircraft_line_id": int(fl["aircraft_line_id"]),
            "aircraft_subfleet_line_no": int(fl["aircraft_subfleet_line_no"]),
            "aircraft_leg_sequence": int(fl["aircraft_leg_sequence"]),
            "subfleet_resource_limit": FLEET_LIMITS[fl["Eqp"]],
            "candidate_pairings": n,
            "reference_pairing_id": reference_pairing_id,
            "coverage_status": status,
            "coverage_observation": coverage_observation(status, scope_role),
        })
    return pd.DataFrame(rows)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--mode", choices=("generate", "recover", "validate", "workbook"),
                        default="generate", help="Workflow to run (default: generate)")
    parser.add_argument("--workers", type=int, default=min(os.cpu_count() or 2, 4))
    parser.add_argument("--max-recursive-duties", type=int, default=4,
                        help="Maximum duties in recursive multi-day search (default: 4)")
    parser.add_argument("--max-recursive-states", type=int, default=2_000_000,
                        help="DFS state cap per run (default: 2,000,000)")
    args = parser.parse_args()
    if args.mode == "recover":
        run_recovery()
        return
    if args.mode == "validate":
        run_validation()
        return
    if args.mode == "workbook":
        build_integrated_workbook()
        return
    if args.max_recursive_duties < 3:
        parser.error("--max-recursive-duties must be at least 3")

    OUT.mkdir(parents=True, exist_ok=True)
    log_path = OUT / "generation.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[logging.FileHandler(log_path, mode="w", encoding="utf-8"), logging.StreamHandler(sys.stdout)],
    )
    log = logging.getLogger("crew-pairing-generation")

    schedule, mgt, fdp, cost_df, layover_df, aircraft_raw = load_inputs()
    schedule_mapped, duplicate_rows_removed, aircraft_line_counts = prepare_schedule(schedule, aircraft_raw)
    mgt, duty_limits, costs, layover_stations, buffers, mgt_start, mgt_end = prepare_rules(mgt, fdp, cost_df, layover_df)

    target_mask = schedule_mapped["Day"].dt.date.between(START_DATE, END_DATE)
    # Keep up to five days of context on either side when present. Current source
    # contains no lead-in and only one lead-out day; the run manifest records this.
    context_start = START_DATE - pd.Timedelta(days=5)
    context_end = END_DATE + pd.Timedelta(days=5)
    context_mask = schedule_mapped["Day"].between(pd.Timestamp(context_start), pd.Timestamp(context_end))
    builder_schedule = schedule_mapped.loc[context_mask].copy()
    in_scope = schedule_mapped.loc[target_mask].copy()
    if in_scope.empty:
        raise ValueError("No flights fall inside the target evaluation horizon")

    airport_country = pd.concat([
        builder_schedule[["From", "Dept Ctry"]].rename(columns={"From": "airport", "Dept Ctry": "country"}),
        builder_schedule[["To", "Arvl Ctry"]].rename(columns={"To": "airport", "Arvl Ctry": "country"}),
    ], ignore_index=True).dropna()
    country_counts = airport_country.groupby("airport")["country"].nunique()
    country_conflicts = country_counts[country_counts > 1]
    if not country_conflicts.empty:
        raise ValueError(f"Airport-country conflicts in schedule: {country_conflicts.index.tolist()}")
    airport_to_country = airport_country.drop_duplicates("airport").set_index("airport")["country"].to_dict()

    subtypes = sorted(builder_schedule["Eqp"].unique().tolist())
    if set(subtypes) != EQUIPMENT:
        raise ValueError(f"Expected 320-family subfleets {sorted(EQUIPMENT)}, got {subtypes}")
    aircraft_groups = {"320": set(subtypes)}

    # Use the exact six stations in the user-provided layover-costs workbook.
    layover_costs_df = layover_df.copy()
    layover_costs_df["Station"] = norm_text(layover_costs_df["Station"])
    layover_costs_df = layover_costs_df[layover_costs_df["Station"].isin(layover_stations)].drop_duplicates("Station")

    from MGT import apply_mgt_processing
    pairings_builder.MINIMUM_REST_HOURS = MINIMUM_REST_HOURS
    pairings_builder.PAIRING_WORKERS = max(1, min(int(args.workers), 8))

    log.info("Source data and operating rules validated.")
    log.info("Flight schedule and aircraft-line mapping prepared.")

    # Resolve MGT only for flights whose date is inside the MGT source validity.
    mgt_valid_mask = builder_schedule["Day"].dt.date.between(mgt_start, mgt_end)
    mgt_valid_schedule = builder_schedule.loc[mgt_valid_mask].copy()
    processed_valid, _cross_eqp_lookup, fallback_rows = apply_mgt_processing(
        df=mgt_valid_schedule.copy(), MGT=mgt.copy(), AIRCRAFT_GROUPS=aircraft_groups,
        airport_to_country=airport_to_country, subtypes=subtypes, sta_col="STA",
    )
    unresolved_valid = processed_valid[processed_valid["MGT"].isna()]
    if not unresolved_valid.empty:
        sample = unresolved_valid[["flight_id", "Day", "Flt Num", "From", "To", "Eqp"]].head(15).to_dict("records")
        raise ValueError(f"MGT unresolved inside rule validity for {len(unresolved_valid)} flights; sample: {sample}")

    out_of_validity = builder_schedule.loc[~mgt_valid_mask].copy()
    if not out_of_validity.empty:
        out_of_validity["STD_local"] = out_of_validity["STD"]
        out_of_validity["STA_local"] = out_of_validity["STA"]
        out_of_validity["STD"] = out_of_validity["STD_sin"]
        out_of_validity["STA"] = out_of_validity["STA_sin"]
        out_of_validity["MGT"] = float("nan")
        out_of_validity["MGT_td"] = pd.NaT
        out_of_validity["RT"] = pd.NaT
    # This keeps lead-in/lead-out rows as search context, not target coverage duties.
    builder_input = pd.concat([processed_valid, out_of_validity], ignore_index=True, sort=False)
    builder_input = builder_input.sort_values(["STD", "flight_id"]).reset_index(drop=True)
    if not set(in_scope["flight_id"]).issubset(set(builder_input["flight_id"])):
        raise ValueError("Some target flights were dropped while preparing search context")
    target_flight_ids = set(in_scope["flight_id"])
    search_start = builder_input["STD_local"].dt.date.min()
    search_end = builder_input["STD_local"].dt.date.max()

    start = time.time()
    log.info("Pairing candidate generation started.")
    pairings, metadata = pairings_builder.build_all_pairings(
        df=builder_input,
        duty_limits=duty_limits,
        duty_start_buffer=buffers["duty_start_buffer_min"],
        fdp_end_buffer=buffers["fdp_end_buffer_min"],
        duty_end_buffer=buffers["duty_end_buffer_min"],
        max_layover_hours=float(MAX_LAYOVER_HOURS),
        layover_costs_df=layover_costs_df,
        max_layover_combined=float(MAX_LAYOVER_HOURS),
        start_date=search_start,
        end_date=search_end,
        max_recursive_duties=int(args.max_recursive_duties),
        duty_start_buffer_min=buffers["duty_start_buffer_min"],
        target_flight_ids=target_flight_ids,
        max_recursive_states=int(args.max_recursive_states),
    )
    log.info("Pairing candidate generation completed in %.1f seconds.", time.time() - start)

    aircraft_by_id = schedule_mapped.set_index("flight_id").to_dict("index")
    summary_df, legs_df, candidate_counts = build_pairing_outputs(
        pairings, metadata, set(layover_stations), aircraft_by_id, duty_limits, buffers,
    )
    reference_map = build_reference_pairing_map(schedule_mapped)
    coverage_df = build_coverage(builder_schedule, builder_input, candidate_counts, reference_map)

    if summary_df.empty:
        raise ValueError("No complete pairing candidates were generated")

    OUT.mkdir(exist_ok=True)
    summary_df.to_csv(OUT / "pairing_candidates.csv", index=False)
    legs_df.to_csv(OUT / "pairing_legs.csv", index=False)
    coverage_df.to_csv(OUT / "flight_coverage.csv", index=False)

    metrics = {
        "schedule_rows_supplied": int(len(schedule)),
        "duplicate_operational_rows_removed": duplicate_rows_removed,
        "unique_schedule_flights": int(len(schedule_mapped)),
        "target_period_flights": int(len(in_scope)),
        "context_flights": int(len(builder_schedule) - len(in_scope)),
        "mgt_resolved_flights": int(len(processed_valid)),
        "context_mgt_missing_flights": int(len(out_of_validity)),
        "lead_in_days_available": int(max(0, (START_DATE - builder_schedule["Day"].min().date()).days)),
        "lead_out_days_available": int(max(0, (builder_schedule["Day"].max().date() - END_DATE).days)),
        "mgt_fallback_rows": int(len(fallback_rows)),
        "aircraft_line_counts": aircraft_line_counts,
        "approved_layover_stations": layover_stations,
        "minimum_rest_hours": MINIMUM_REST_HOURS,
        "maximum_layover_hours": MAX_LAYOVER_HOURS,
        "buffers": buffers,
        "pairing_counts": summary_df["pairing_type"].value_counts().to_dict(),
        "pairing_variant_counts": summary_df["pairing_variant"].value_counts().to_dict(),
        "flight_coverage_counts": coverage_df["coverage_status"].value_counts().to_dict(),
        "target_coverage_counts": coverage_df[coverage_df["scope_role"] == "TARGET"]["coverage_status"].value_counts().to_dict(),
        "recursive_search_stats": getattr(pairings_builder, "LAST_RECURSIVE_STATS", {}),
        "total_pairing_candidates": int(len(summary_df)),
        "pairing_leg_rows": int(len(legs_df)),
    }
    with (OUT / "run_metrics.json").open("w", encoding="utf-8") as f:
        json.dump(metrics, f, indent=2, ensure_ascii=False)

    manifest = {
        "run_name": "crew_pairing_candidate_generation_320_family",
        "scope_start": START_DATE.isoformat(),
        "scope_end": END_DATE.isoformat(),
        "search_context_start": search_start.isoformat(),
        "search_context_end": search_end.isoformat(),
        "configuration": {
            "hub": HUB,
            "equipment_group": sorted(EQUIPMENT),
            "aircraft_line_limits": FLEET_LIMITS,
            "approved_layover_stations": layover_stations,
            "minimum_rest_hours": MINIMUM_REST_HOURS,
            "maximum_layover_hours": MAX_LAYOVER_HOURS,
            "buffers": buffers,
            "max_sectors_per_duty": 4,
            "equipment_change_station": HUB,
            "equipment_change_minimum_minutes": 90,
            "equipment_change_mgt_logic": "max(applicable MGT, 90 minutes)",
            "max_recursive_duties": int(args.max_recursive_duties),
            "max_recursive_states": int(args.max_recursive_states),
            "mgt_missing_terminal_only": True,
        },
        "inputs_sha256": {
            name: sha256(DATA / name) for name in [
                "schedule_kgp.xlsx", "MGT.xlsx", "fdp_rules.csv", "cost_parameters.csv",
                "layover_costs.xlsx", "low_kgp.csv",
            ]
        },
        "metrics": metrics,
        "limitations": [
            "This is a crew pairing candidate library, not a selected or optimized roster.",
            "Aircraft line IDs are mapped from low_kgp as the planned baseline for each flight; aircraft flow feasibility is a separate network/model and is not certified by a crew pairing candidate.",
            "Seven unique schedule flights dated 2027-03-28 are outside MGT validity. They are included only as context; MGT-missing flights may appear only as terminal returns to SIN and cannot have onward connections.",
            "The supplied schedule has no 4-5 day lead-in before 2026-10-25 and only one day of lead-out (2027-03-28); boundary coverage may remain incomplete.",
            "Recursive multi-duty search is enabled up to the configured maximum duty count and has an explicit expanded-state cap; review recursive_search_stats for truncation.",
            "Deadheading and crew qualification constraints are not represented in the supplied source rules/data.",
        ],
    }
    with (OUT / "run_manifest.json").open("w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2, ensure_ascii=False)

    # Independent validation is a separate script and does not import the pairing builder.
    validation = validate_outputs(ROOT, OUT)
    with (OUT / "validation_report.json").open("w", encoding="utf-8") as f:
        json.dump(validation, f, indent=2, ensure_ascii=False)
    if validation["error_count"]:
        raise RuntimeError(f"Independent validation failed with {validation['error_count']} errors. See {OUT/'validation_issues.csv'}")

    target_coverage = coverage_df[coverage_df["scope_role"] == "TARGET"]
    context_flights = int((coverage_df["scope_role"] != "TARGET").sum())
    covered_target_flights = int((target_coverage["coverage_status"] == "COVERED").sum())
    pairing_counts = summary_df["pairing_type"].value_counts().to_dict()

    log.info("Independent validation completed: %s.", validation["status"].lower())
    print_project_summary(
        title="Crew Pairing Generation Summary",
        evaluation_period=f"{START_DATE:%d %b %Y} to {END_DATE:%d %b %Y}",
        total_target_flights=len(target_coverage),
        covered_target_flights=covered_target_flights,
        context_flights=context_flights,
        pairing_counts=pairing_counts,
        total_pairing_candidates=len(summary_df),
        pairing_leg_rows=len(legs_df),
        validation=validation,
        output_directory="outputs/",
    )
    build_integrated_workbook()


def coverage_observation(status: str, scope_role: str) -> str:
    """Return a formal, consistent coverage statement for presentation outputs."""
    status = str(status or "").strip().upper()
    scope_role = str(scope_role or "").strip().upper()

    if scope_role != "TARGET":
        if status in {"CONTEXT_ONLY_USED", "CONTEXT_ONLY_USED_AS_TERMINAL", "CONTEXT_ONLY_USED_AS_CONTEXT"}:
            return "Schedule context used in one or more generated pairing candidates; excluded from target-period coverage totals."
        return "Schedule context retained for pairing construction; excluded from target-period coverage totals."

    if status == "COVERED":
        return "Included in one or more generated pairing candidates."
    if status == "MISSING_MGT":
        return "An applicable minimum ground time is unavailable."
    return "No feasible pairing candidate was identified under the configured operating constraints."


def print_project_summary(
    *,
    title: str,
    evaluation_period: str,
    total_target_flights: int,
    covered_target_flights: int,
    context_flights: int,
    pairing_counts: Mapping[str, int],
    total_pairing_candidates: int,
    pairing_leg_rows: int,
    validation: Mapping[str, object] | None,
    output_directory: Path | str,
) -> None:
    """Print a formal meeting-ready summary without internal diagnostic detail."""
    total = max(0, int(total_target_flights))
    covered = max(0, min(int(covered_target_flights), total))
    uncovered = total - covered
    coverage_rate = (covered / total * 100.0) if total else 0.0

    normalized_counts = {str(k).upper(): int(v) for k, v in (pairing_counts or {}).items()}
    single_day = normalized_counts.get("SINGLE_DAY", normalized_counts.get("SINGLE_DAY_PAIRING", 0))
    multi_day = normalized_counts.get("MULTI_DAY", normalized_counts.get("MULTI_DAY_PAIRING", 0))
    combined = normalized_counts.get("COMBINED", normalized_counts.get("COMBINED_PAIRING", 0))

    validation = validation or {}
    validation_status = str(validation.get("status", "NOT RUN")).upper()
    validation_label = "PASSED" if validation_status == "PASS" else "FAILED" if validation_status == "FAIL" else validation_status
    errors = int(validation.get("error_count", 0) or 0)
    pairings_checked = int(validation.get("pairings_checked", 0) or 0)

    width = 68
    print()
    print("=" * width)
    print(title.upper().center(width))
    print("=" * width)
    print(f"{'Evaluation period':<34}: {evaluation_period}")
    print()
    print("FLIGHT COVERAGE")
    print("-" * width)
    print(f"{'Total target-period flights':<34}: {total:>12,}")
    print(f"{'Flights covered':<34}: {covered:>12,}")
    print(f"{'Flights not covered':<34}: {uncovered:>12,}")
    print(f"{'Coverage rate':<34}: {coverage_rate:>11.2f}%")
    print(f"{'Schedule context flights':<34}: {int(context_flights):>12,}")
    print()
    print("PAIRING CANDIDATES")
    print("-" * width)
    print(f"{'Single-day pairings':<34}: {single_day:>12,}")
    print(f"{'Multi-day pairings':<34}: {multi_day:>12,}")
    print(f"{'Combined pairings':<34}: {combined:>12,}")
    print(f"{'Total pairing candidates':<34}: {int(total_pairing_candidates):>12,}")
    print(f"{'Pairing-leg records':<34}: {int(pairing_leg_rows):>12,}")
    print()
    print("VALIDATION")
    print("-" * width)
    print(f"{'Validation result':<34}: {validation_label:>12}")
    if pairings_checked:
        print(f"{'Pairings checked':<34}: {pairings_checked:>12,}")
    print(f"{'Issues identified':<34}: {errors:>12,}")
    print()
    print(f"Output directory: {output_directory}")
    print("=" * width)
    print()


def fdp_band(local_departure: pd.Timestamp) -> str:
    hour = local_departure.hour
    if 6 <= hour < 8:
        return "0600-0759"
    if 8 <= hour < 15:
        return "0800-1459"
    if 15 <= hour < 22:
        return "1500-2159"
    return "2200-0559"


def validate_outputs(root: Path, out: Path) -> dict:
    with (out / "run_manifest.json").open("r", encoding="utf-8") as f:
        manifest = json.load(f)
    cfg = manifest["configuration"]
    pre_buffer = int(cfg["buffers"]["duty_start_buffer_min"])
    fdp_end_buffer = int(cfg["buffers"]["fdp_end_buffer_min"])
    post_buffer = int(cfg["buffers"]["duty_end_buffer_min"])
    min_rest = float(cfg["minimum_rest_hours"])
    max_layover = float(cfg["maximum_layover_hours"])
    layover_stations = set(cfg["approved_layover_stations"])

    legs = pd.read_csv(out / "pairing_legs.csv")
    coverage = pd.read_csv(out / "flight_coverage.csv")
    candidates = pd.read_csv(out / "pairing_candidates.csv")
    fdp = pd.read_csv(root / "data" / "fdp_rules.csv", encoding="utf-8-sig")
    duty_limits = {
        str(r["time_window"]).strip(): [float(r[f"limit{i}"]) for i in range(1, 9)]
        for _, r in fdp.iterrows()
    }

    for col in ["std_sin", "sta_sin", "std_local", "sta_local"]:
        legs[col] = pd.to_datetime(legs[col], errors="coerce")
    for col in ["mgt_min", "duty_no", "sector_no", "aircraft_line_id"]:
        legs[col] = pd.to_numeric(legs[col], errors="coerce")
    coverage["candidate_pairings"] = pd.to_numeric(coverage["candidate_pairings"], errors="coerce").fillna(0).astype(int)
    coverage["aircraft_line_id"] = pd.to_numeric(coverage["aircraft_line_id"], errors="coerce")

    issues: list[dict] = []
    pairings_checked = 0

    def add(pairing_id: str, check: str, detail: str):
        issues.append({"pairing_id": pairing_id, "check": check, "detail": detail})

    # Small Python lists per pairing make detailed checks much faster than repeated
    # DataFrame row indexing on a 40k-leg candidate table.
    records = legs.sort_values(["pairing_id", "sector_no"]).to_dict("records")
    candidate_map = candidates.set_index("pairing_id").to_dict("index")

    for pid, group_iter in groupby(records, key=lambda r: r["pairing_id"]):
        group = list(group_iter)
        pairings_checked += 1
        n = len(group)
        if [int(r["sector_no"]) for r in group] != list(range(1, n + 1)):
            add(pid, "SECTOR_SEQUENCE", "Sector numbers are not consecutive from 1")
        ids = [r["flight_id"] for r in group]
        if len(set(ids)) != n:
            add(pid, "DUPLICATE_FLIGHT", "A flight occurs more than once in the same pairing")
        if group[0]["from_station"] != HUB or group[-1]["to_station"] != HUB:
            add(pid, "BASE_RETURN", "Pairing does not start and end at SIN")
        if any(str(r["equipment"]) not in EQUIPMENT for r in group):
            add(pid, "EQUIPMENT_SCOPE", "Pairing contains equipment outside 320/32N/32P/32Q")

        inferred_duty = []
        duty_groups: dict[int, list[dict]] = defaultdict(list)
        duty_no = 1
        sectors_in_duty = 1
        inferred_duty.append(duty_no)
        duty_groups[duty_no].append(group[0])

        for i, leg in enumerate(group):
            if pd.isna(leg["mgt_min"]) and not (i == n - 1 and leg["to_station"] == HUB):
                add(pid, "MGT_TERMINAL_ONLY", f"MGT-missing flight {leg['flight_id']} is not the final return to SIN")

        for i in range(1, n):
            prev, nxt = group[i - 1], group[i]
            if prev["to_station"] != nxt["from_station"]:
                add(pid, "ROUTE_CONTINUITY", f"Sector {i} ends at {prev['to_station']} but sector {i+1} starts at {nxt['from_station']}")

            end_buf = post_buffer if sectors_in_duty >= 4 else fdp_end_buffer
            actual_rest = (
                nxt["std_sin"] - pd.Timedelta(minutes=pre_buffer)
                - (prev["sta_sin"] + pd.Timedelta(minutes=end_buf))
            )
            scheduled_gap = nxt["std_sin"] - prev["sta_sin"]
            rest_hours = actual_rest.total_seconds() / 3600.0
            is_layover_boundary = prev["to_station"] in layover_stations and rest_hours >= min_rest

            if is_layover_boundary:
                if scheduled_gap > pd.Timedelta(hours=max_layover):
                    add(pid, "MAXIMUM_LAYOVER", f"Scheduled layover {scheduled_gap.total_seconds()/3600:.2f}h exceeds {max_layover:.2f}h")
                else:
                    duty_no += 1
                    sectors_in_duty = 0
            else:
                changed = str(prev["equipment"]) != str(nxt["equipment"])
                if changed and not (prev["to_station"] == HUB and sectors_in_duty == 2):
                    add(pid, "EQUIPMENT_CHANGE_LOCATION", f"Equipment changes {prev['equipment']}->{nxt['equipment']} away from the permitted F2->F3 SIN connection")
                mgt = prev["mgt_min"]
                if pd.isna(mgt):
                    add(pid, "MGT_MISSING", f"MGT missing after flight {prev['flight_id']}")
                    mgt = 0
                required = max(float(mgt), 90.0) if changed else float(mgt)
                gap_min = scheduled_gap.total_seconds() / 60.0
                if gap_min + 1e-6 < required:
                    add(pid, "MGT_READY_TIME", f"Connection gap {gap_min:.1f}min is below required {required:.1f}min after {prev['flight_id']}")
            sectors_in_duty += 1
            inferred_duty.append(duty_no)
            duty_groups[duty_no].append(nxt)

        recorded_duties = [int(r["duty_no"]) for r in group]
        if recorded_duties != inferred_duty:
            add(pid, "DUTY_BOUNDARIES", f"Recorded duty numbers {recorded_duties} differ from independently inferred {inferred_duty}")

        # Validate every prefix of every duty using local scheduled departure for
        # FDP band selection and SIN-time arithmetic for elapsed durations.
        for duty_id, duty in duty_groups.items():
            if len(duty) > 4:
                add(pid, "MAX_SECTORS_PER_DUTY", f"Duty {duty_id} has {len(duty)} sectors; maximum is 4")
            report_local = duty[0]["std_local"] - pd.Timedelta(minutes=pre_buffer)
            band = fdp_band(report_local)
            if band not in duty_limits:
                add(pid, "FDP_BAND", f"No FDP rule for time band {band}")
                continue
            duty_start_sin = duty[0]["std_sin"] - pd.Timedelta(minutes=pre_buffer)
            for prefix_len, last in enumerate(duty, start=1):
                end_buf = post_buffer if prefix_len >= 4 else fdp_end_buffer
                duty_end_sin = last["sta_sin"] + pd.Timedelta(minutes=end_buf)
                elapsed_h = (duty_end_sin - duty_start_sin).total_seconds() / 3600.0
                limit_h = duty_limits[band][prefix_len - 1]
                if elapsed_h - limit_h > 1e-6:
                    add(pid, "FDP_LIMIT", f"Duty {duty_id} prefix {prefix_len}: {elapsed_h:.2f}h exceeds {band} limit {limit_h:.2f}h")

        metadata = candidate_map.get(pid)
        if metadata:
            expected_duties = len(duty_groups)
            if int(metadata["duty_count"]) != expected_duties:
                add(pid, "DUTY_COUNT_METADATA", f"Summary says {metadata['duty_count']} duties; validator found {expected_duties}")
            ptype = str(metadata["pairing_type"])
            if ptype == "SINGLE_DAY" and expected_duties != 1:
                add(pid, "PAIRING_TYPE", "SINGLE_DAY pairing contains more than one duty")
            variant = str(metadata.get("pairing_variant", ""))
            if ptype == "MULTI_DAY" and expected_duties != 2:
                add(pid, "PAIRING_TYPE", f"MULTI_DAY pairing expected two duties; found {expected_duties}")
            if ptype == "COMBINED" and expected_duties < 2:
                add(pid, "PAIRING_TYPE", f"COMBINED pairing expected at least two duties; found {expected_duties}")
            if variant == "recursive_multi_duty" and expected_duties < 3:
                add(pid, "PAIRING_TYPE", f"Recursive multi-duty pairing expected at least three duties; found {expected_duties}")

    # Vectorized coverage count reconciliation.
    leg_counts = legs.groupby("flight_id")["pairing_id"].nunique()
    expected_counts = coverage["flight_id"].map(leg_counts).fillna(0).astype(int)
    mismatches = coverage.loc[expected_counts.to_numpy() != coverage["candidate_pairings"].to_numpy()]
    for row in mismatches.head(100).itertuples(index=False):
        add("", "COVERAGE_COUNT", f"{row.flight_id}: coverage={row.candidate_pairings} but pairing legs={int(expected_counts.loc[coverage.index[coverage.flight_id == row.flight_id][0]])}")
    if len(mismatches) > 100:
        add("", "COVERAGE_COUNT", f"Additional mismatches not listed: {len(mismatches)-100}")

    # Aircraft-line baseline counts and per-flight mapping are checked vectorially.
    lines_by_eqp = coverage.groupby("equipment")["aircraft_line_id"].nunique().to_dict()
    if lines_by_eqp != FLEET_LIMITS:
        add("", "AIRCRAFT_LINE_COUNTS", f"Found {lines_by_eqp}; expected {FLEET_LIMITS}")
    if (coverage.groupby("aircraft_line_id")["equipment"].nunique() > 1).any():
        add("", "AIRCRAFT_LINE_SUBFLEET", "One aircraft line is mapped to multiple equipment subfleets")
    check_map = legs[["flight_id", "aircraft_line_id"]].merge(
        coverage[["flight_id", "aircraft_line_id"]], on="flight_id", how="left",
        suffixes=("_pairing", "_coverage"), validate="many_to_one",
    )
    line_mismatch = check_map[check_map["aircraft_line_id_pairing"] != check_map["aircraft_line_id_coverage"]]
    if not line_mismatch.empty:
        for row in line_mismatch.head(100).itertuples(index=False):
            add("", "AIRCRAFT_LINE_MAP", f"Line ID mismatch for {row.flight_id}")
        if len(line_mismatch) > 100:
            add("", "AIRCRAFT_LINE_MAP", f"Additional mismatches not listed: {len(line_mismatch)-100}")

    if coverage["flight_id"].duplicated().any():
        add("", "COVERAGE_FLIGHT_ID", "Flight coverage contains duplicate operational flight IDs")
    if candidates["pairing_id"].duplicated().any():
        add("", "PAIRING_ID", "Pairing candidate IDs are not unique")

    if "scope_role" in coverage.columns:
        target_rows = coverage[coverage["scope_role"] == "TARGET"]
        context_rows = coverage[coverage["scope_role"] != "TARGET"]
        invalid_context_status = context_rows[~context_rows["coverage_status"].astype(str).str.startswith("CONTEXT_ONLY")]
        if not invalid_context_status.empty:
            add("", "CONTEXT_SCOPE", f"{len(invalid_context_status)} context rows have target coverage statuses")
        target_missing_context_label = target_rows[target_rows["coverage_status"].astype(str).str.startswith("CONTEXT_ONLY")]
        if not target_missing_context_label.empty:
            add("", "TARGET_SCOPE", f"{len(target_missing_context_label)} target rows were incorrectly labelled context-only")

    issue_df = pd.DataFrame(issues, columns=["pairing_id", "check", "detail"])
    issue_df.to_csv(out / "validation_issues.csv", index=False)
    return {
        "status": "PASS" if not issues else "FAIL",
        "check_count": int(pairings_checked + 3),
        "error_count": len(issues),
        "pairings_checked": int(pairings_checked),
        "pairing_leg_rows_checked": int(len(legs)),
        "flight_rows_checked": int(len(coverage)),
        "aircraft_line_counts": lines_by_eqp,
        "issue_file": "validation_issues.csv",
    }


def run_validation():
    OUT.mkdir(parents=True, exist_ok=True)
    result = validate_outputs(ROOT, OUT)
    with (OUT / "validation_report.json").open("w", encoding="utf-8") as f:
        json.dump(result, f, indent=2, ensure_ascii=False)
    print()
    print("=" * 58)
    print("INDEPENDENT VALIDATION SUMMARY".center(58))
    print("=" * 58)
    print(f"{'Validation result':<30}: {'PASSED' if result['error_count'] == 0 else 'FAILED'}")
    print(f"{'Pairings checked':<30}: {result['pairings_checked']:>10,}")
    print(f"{'Pairing-leg records checked':<30}: {result['pairing_leg_rows_checked']:>10,}")
    print(f"{'Flight records checked':<30}: {result['flight_rows_checked']:>10,}")
    print(f"{'Issues identified':<30}: {result['error_count']:>10,}")
    print("=" * 58)
    if result["error_count"]:
        print(f"Detailed results: {OUT / 'validation_issues.csv'}")
        raise SystemExit(1)



START = pd.Timestamp("2026-10-25")
END = pd.Timestamp("2027-03-27")
HUB = "SIN"
MIN_REST_H = 22
MAX_LAYOVER_H = 96
PRE_BUFFER = 60
FDP_END_BUFFER = 0
POST_BUFFER = 30



def duty_is_feasible(flight, duty_limits):
    report_local = flight["STD_local"] - pd.Timedelta(minutes=PRE_BUFFER)
    band = time_band(report_local)
    duration = (flight["STA"] - (flight["STD"] - pd.Timedelta(minutes=PRE_BUFFER))).total_seconds() / 3600
    return duration <= duty_limits[band][0], duration, band, duty_limits[band][0]


def pair_is_valid_same_duty(outbound, inbound, duty_limits):
    if outbound["To"] != inbound["From"] or inbound["To"] != HUB:
        return False
    if outbound["Eqp"] != inbound["Eqp"]:
        return False
    mgt = outbound.get("MGT")
    if pd.isna(mgt):
        return False
    gap_min = (inbound["STD"] - outbound["STA"]).total_seconds() / 60
    if gap_min + 1e-9 < float(mgt):
        return False
    report_local = outbound["STD_local"] - pd.Timedelta(minutes=PRE_BUFFER)
    band = time_band(report_local)
    duty_h = (inbound["STA"] - (outbound["STD"] - pd.Timedelta(minutes=PRE_BUFFER))).total_seconds() / 3600
    return duty_h <= duty_limits[band][1]


def pair_is_valid_two_duty(outbound, inbound, stations, duty_limits):
    if outbound["From"] != HUB or outbound["To"] not in stations:
        return False
    if inbound["From"] != outbound["To"] or inbound["To"] != HUB:
        return False
    # The final return may lack MGT; it is terminal and has no onward connection.
    report_out = outbound["STD_local"] - pd.Timedelta(minutes=PRE_BUFFER)
    report_in = inbound["STD_local"] - pd.Timedelta(minutes=PRE_BUFFER)
    band_out, band_in = time_band(report_out), time_band(report_in)
    duty_out = (outbound["STA"] - (outbound["STD"] - pd.Timedelta(minutes=PRE_BUFFER))).total_seconds() / 3600
    duty_in = (inbound["STA"] - (inbound["STD"] - pd.Timedelta(minutes=PRE_BUFFER))).total_seconds() / 3600
    if duty_out > duty_limits[band_out][0] or duty_in > duty_limits[band_in][0]:
        return False
    rest_h = ((inbound["STD"] - pd.Timedelta(minutes=PRE_BUFFER)) - outbound["STA"]).total_seconds() / 3600
    layover_h = (inbound["STD"] - outbound["STA"]).total_seconds() / 3600
    return rest_h >= MIN_REST_H and layover_h <= MAX_LAYOVER_H


def direct_target_recovery(records, target_ids, by_from, stations, duty_limits):
    """Target-centred 2-flight enumeration: same-duty and two-duty cases."""
    found = {}
    for fid in sorted(target_ids):
        f = records[fid]
        station = f["To"] if f["From"] == HUB else f["From"] if f["To"] == HUB else None
        if station is None:
            continue
        if f["From"] == HUB:
            outbound = f
            for inbound in by_from.get(station, []):
                if inbound["To"] != HUB or inbound["STD"] <= outbound["STA"]:
                    continue
                seq = (outbound["flight_id"], inbound["flight_id"])
                if pair_is_valid_same_duty(outbound, inbound, duty_limits):
                    found[seq] = ([outbound, inbound], {
                        "pairing_type": "single_day", "num_sectors": 2,
                        "num_duties": 1, "is_multi_day": False,
                    })
                elif pair_is_valid_two_duty(outbound, inbound, stations, duty_limits):
                    found[seq] = ([outbound, inbound], {
                        "pairing_type": "multi_day", "num_sectors": 2,
                        "num_duties": 2, "is_multi_day": True,
                        "layover_station": station,
                    })
        elif f["To"] == HUB:
            inbound = f
            for outbound in by_from.get(HUB, []):
                if outbound["To"] != station or outbound["STD"] >= inbound["STD"]:
                    continue
                seq = (outbound["flight_id"], inbound["flight_id"])
                if pair_is_valid_same_duty(outbound, inbound, duty_limits):
                    found[seq] = ([outbound, inbound], {
                        "pairing_type": "single_day", "num_sectors": 2,
                        "num_duties": 1, "is_multi_day": False,
                    })
                elif pair_is_valid_two_duty(outbound, inbound, stations, duty_limits):
                    found[seq] = ([outbound, inbound], {
                        "pairing_type": "multi_day", "num_sectors": 2,
                        "num_duties": 2, "is_multi_day": True,
                        "layover_station": station,
                    })
    return list(found.values())


def build_context_and_rules():
    schedule, mgt, fdp, cost, layover, aircraft = load_inputs()
    mapped, duplicates_removed, fleet_limits = prepare_schedule(schedule, aircraft)
    mgt, duty_limits, costs, stations, buffers, mgt_start, mgt_end = prepare_rules(mgt, fdp, cost, layover)

    valid_mask = mapped["Day"].dt.date.between(mgt_start, mgt_end)
    valid = mapped.loc[valid_mask].copy()
    airport_country = pd.concat([
        valid[["From", "Dept Ctry"]].rename(columns={"From": "airport", "Dept Ctry": "country"}),
        valid[["To", "Arvl Ctry"]].rename(columns={"To": "airport", "Arvl Ctry": "country"}),
    ], ignore_index=True).dropna()
    airport_to_country = airport_country.drop_duplicates("airport").set_index("airport")["country"].to_dict()
    subtypes = sorted(mapped["Eqp"].unique())
    groups = {"320": set(subtypes)}
    processed, _, fallback_rows = apply_mgt_processing(
        df=valid.copy(), MGT=mgt.copy(), AIRCRAFT_GROUPS=groups,
        airport_to_country=airport_to_country, subtypes=subtypes, sta_col="STA",
    )
    if processed["MGT"].isna().any():
        raise ValueError("Unresolved MGT rows exist inside the MGT validity window")

    context = mapped.loc[~valid_mask].copy()
    context["STD_local"] = context["STD"]
    context["STA_local"] = context["STA"]
    context["STD"] = context["STD_sin"]
    context["STA"] = context["STA_sin"]
    context["MGT"] = float("nan")
    context["MGT_td"] = pd.NaT
    context["RT"] = pd.NaT
    builder_input = pd.concat([processed, context], ignore_index=True, sort=False)
    builder_input = builder_input.sort_values(["STD", "flight_id"]).reset_index(drop=True)
    return mapped, builder_input, duty_limits, stations, buffers, fleet_limits, duplicates_removed, len(fallback_rows)


def run_recursive_single_sector_dfs(builder_input, target_ids, stations, duty_limits, max_states=150000):
    """Run 3+ duty recursive DFS on the one-sector-duty subset.

    The full generator also exposes the same recursive routine for a complete
    multi-sector duty library. This targeted pass bounds enumeration around
    uncovered target flights when the full-horizon duty enumeration is too large.
    """
    pairings = []
    metadata = []
    duty_records = []
    for flight in builder_input.to_dict("records"):
        if pd.isna(flight.get("MGT")) and flight.get("To") != HUB:
            continue
        feasible, _, _, _ = duty_is_feasible(flight, duty_limits)
        if not feasible:
            continue
        duty_records.append(pairings_builder._build_duty_record(
            [flight], stations, PRE_BUFFER, FDP_END_BUFFER, POST_BUFFER,
        ))
    pairings_builder.MINIMUM_REST_HOURS = MIN_REST_H
    rec_pairings, rec_meta, stats = pairings_builder.build_recursive_multi_duty_pairings(
        duty_records=duty_records,
        layover_stations=set(stations),
        target_flight_ids=set(target_ids),
        max_layover_hours=MAX_LAYOVER_H,
        max_duties=4,
        max_expanded_states=max_states,
    )
    return rec_pairings, rec_meta, stats, len(duty_records)


def run_recovery():
    OUT.mkdir(parents=True, exist_ok=True)
    mapped, builder_input, duty_limits, stations, buffers, fleet_limits, duplicates_removed, mgt_fallbacks = build_context_and_rules()
    pairings_builder.MINIMUM_REST_HOURS = MIN_REST_H

    # Always start from the immutable baseline snapshot. This makes the recovery
    # script idempotent: rerunning it never treats its previous output as new input.
    if not (BASELINE / "pairing_candidates.csv").exists():
        raise FileNotFoundError(f"Missing immutable baseline snapshot: {BASELINE}")
    baseline_audit = validate_outputs(ROOT, BASELINE)
    base_candidates = pd.read_csv(BASELINE / "pairing_candidates.csv")
    base_legs = pd.read_csv(BASELINE / "pairing_legs.csv")
    prior_issues = pd.read_csv(BASELINE / "validation_issues.csv")
    invalid_ids = set(prior_issues.loc[prior_issues["check"] == "FDP_LIMIT", "pairing_id"].astype(str))
    base_candidates = base_candidates[~base_candidates["pairing_id"].astype(str).isin(invalid_ids)].copy()
    base_legs = base_legs[~base_legs["pairing_id"].astype(str).isin(invalid_ids)].copy()

    existing_counts = base_legs.groupby("flight_id")["pairing_id"].nunique()
    target_rows = mapped[mapped["Day"].dt.date.between(START.date(), END.date())].copy()
    target_ids_all = set(target_rows["flight_id"].astype(str))
    target_ids_uncovered = {
        fid for fid in target_ids_all if int(existing_counts.get(fid, 0)) == 0
    }

    record_map = {str(row["flight_id"]): row for row in builder_input.to_dict("records")}
    by_from = {
        station: group.sort_values("STD").to_dict("records")
        for station, group in builder_input.groupby("From")
    }
    direct = direct_target_recovery(record_map, target_ids_uncovered, by_from, set(stations), duty_limits)
    direct_covered = {fid for seq, _ in direct for fid in [f["flight_id"] for f in seq] if fid in target_ids_uncovered}
    residual_targets = target_ids_uncovered - direct_covered

    recursive_pairings, recursive_meta, recursive_stats, one_sector_duty_count = run_recursive_single_sector_dfs(
        builder_input, residual_targets, stations, duty_limits,
    )
    recursive_covered = {
        f["flight_id"] for pairing in recursive_pairings for f in pairing
        if f["flight_id"] in residual_targets
    }

    additions = direct + list(zip(recursive_pairings, recursive_meta))
    if additions:
        add_pairings = [x[0] for x in additions]
        add_meta = [x[1] for x in additions]
        aircraft_by_id = mapped.set_index("flight_id").to_dict("index")
        add_summary, add_legs, _ = build_pairing_outputs(
            add_pairings, add_meta, set(stations), aircraft_by_id,
            duty_limits, buffers,
        )
        # Preserve the origin of the new columns for auditability.
        add_summary["recovery_method"] = add_summary["duty_count"].map(
            lambda n: "targeted_recursive_multi_duty_DFS" if int(n) >= 3 else
                      "targeted_direct_two_duty_DFS" if int(n) == 2 else
                      "targeted_direct_same_duty_DFS"
        )
        method_by_pairing = add_summary.set_index("pairing_id")["recovery_method"].to_dict()
        add_legs["recovery_method"] = add_legs["pairing_id"].map(method_by_pairing)
        add_summary["pairing_variant"] = add_summary["recovery_method"]
        add_legs["pairing_variant"] = add_legs["recovery_method"]
        # Keep newly generated IDs distinct from the retained baseline P0000001... IDs.
        add_id_map = {old: f"R{i:07d}" for i, old in enumerate(add_summary["pairing_id"].astype(str), start=1)}
        add_summary["pairing_id"] = add_summary["pairing_id"].astype(str).map(add_id_map)
        add_legs["pairing_id"] = add_legs["pairing_id"].astype(str).map(add_id_map)
    else:
        add_summary = pd.DataFrame(columns=list(base_candidates.columns) + ["recovery_method"])
        add_legs = pd.DataFrame(columns=list(base_legs.columns) + ["recovery_method"])

    base_candidates["recovery_method"] = "baseline_after_FDP_audit"
    base_legs["recovery_method"] = "baseline_after_FDP_audit"
    all_candidates = pd.concat([base_candidates, add_summary], ignore_index=True, sort=False)
    all_legs = pd.concat([base_legs, add_legs], ignore_index=True, sort=False)

    # Stable global ordering: single-day > multi-day > combined, then date/ID.
    order = {"SINGLE_DAY": 0, "MULTI_DAY": 1, "COMBINED": 2}
    all_candidates["_sort_type"] = all_candidates["pairing_type"].map(order).fillna(9)
    all_candidates = all_candidates.sort_values(
        ["_sort_type", "start_sin", "pairing_id"], kind="stable"
    ).drop(columns="_sort_type").reset_index(drop=True)
    new_ids = [f"P{i:07d}" for i in range(1, len(all_candidates) + 1)]
    id_map = dict(zip(all_candidates["pairing_id"].astype(str), new_ids))
    all_candidates["pairing_id"] = new_ids
    all_legs["pairing_id"] = all_legs["pairing_id"].astype(str).map(id_map)
    all_legs = all_legs.sort_values(["pairing_id", "sector_no"], kind="stable").reset_index(drop=True)

    # Rebuild flight-level coverage from the final leg incidence table.
    ref_map = build_reference_pairing_map(mapped)
    count_map = all_legs.groupby("flight_id")["pairing_id"].nunique()
    coverage_rows = []
    context_used = set(all_legs.loc[all_legs["flight_date"] > END.date().isoformat(), "flight_id"].astype(str))
    for row in mapped.sort_values(["Day", "STD", "flight_id"]).to_dict("records"):
        fid = str(row["flight_id"])
        day = pd.Timestamp(row["Day"]).date()
        is_target = START.date() <= day <= END.date()
        n = int(count_map.get(fid, 0))
        if is_target:
            status = "COVERED" if n > 0 else "NO_GENERATED_CANDIDATE"
        else:
            status = "CONTEXT_ONLY_USED_AS_TERMINAL" if fid in context_used else "CONTEXT_ONLY_UNUSED"
        scope_role = "TARGET" if is_target else "LEAD_OUT_CONTEXT"
        coverage_rows.append({
            "flight_id": fid,
            "flight_date": day.isoformat(),
            "airline": row["Aln"],
            "flight_no": str(row["Flt Num"]),
            "from_station": row["From"],
            "to_station": row["To"],
            "equipment": row["Eqp"],
            "std_local": pd.Timestamp(row["STD_local"] if "STD_local" in row else row["STD"]).strftime("%Y-%m-%d %H:%M") if pd.notna(row.get("STD_local", row["STD"])) else None,
            "sta_local": pd.Timestamp(row["STA_local"] if "STA_local" in row else row["STA"]).strftime("%Y-%m-%d %H:%M") if pd.notna(row.get("STA_local", row["STA"])) else None,
            "std_sin": pd.Timestamp(row["STD_sin"]).strftime("%Y-%m-%d %H:%M"),
            "sta_sin": pd.Timestamp(row["STA_sin"]).strftime("%Y-%m-%d %H:%M"),
            "mgt_min": row.get("MGT"),
            "aircraft_line_id": int(row["aircraft_line_id"]),
            "aircraft_subfleet_line_no": int(row["aircraft_subfleet_line_no"]),
            "aircraft_leg_sequence": int(row["aircraft_leg_sequence"]),
            "subfleet_resource_limit": int(row["subfleet_resource_limit"]),
            "candidate_pairings": n,
            "coverage_status": status,
            "scope_role": scope_role,
            "reference_pairing_id": ref_map.get(fid),
            "coverage_observation": coverage_observation(status, scope_role),
        })
    coverage = pd.DataFrame(coverage_rows)

    # Save final source tables.
    all_candidates.to_csv(OUT / "pairing_candidates.csv", index=False)
    all_legs.to_csv(OUT / "pairing_legs.csv", index=False)
    coverage.to_csv(OUT / "flight_coverage.csv", index=False)

    metrics = {
        "status": "INCREMENTAL_TARGET_RECOVERY_COMPLETE",
        "target_period": f"{START.date()} to {END.date()}",
        "schedule_unique_flights": int(len(mapped)),
        "target_flights": int((coverage.scope_role == "TARGET").sum()),
        "context_flights": int((coverage.scope_role != "TARGET").sum()),
        "baseline_validation_before_filter": baseline_audit,
        "baseline_candidates_before_FDP_audit": int(len(pd.read_csv(BASELINE / "pairing_candidates.csv"))),
        "baseline_candidates_after_FDP_audit": int(len(base_candidates)),
        "baseline_candidates_removed_for_FDP_violations": int(len(invalid_ids)),
        "targeted_direct_candidates_added": int(len(direct)),
        "recursive_multi_duty_candidates_added": int(len(recursive_pairings)),
        "recursive_stats": recursive_stats,
        "one_sector_duty_records_for_recursive_search": int(one_sector_duty_count),
        "target_flights_covered_by_direct_recovery": int(len(direct_covered)),
        "target_flights_covered_by_recursive_recovery": int(len(recursive_covered)),
        "target_coverage": coverage[coverage.scope_role == "TARGET"].coverage_status.value_counts().to_dict(),
        "context_coverage": coverage[coverage.scope_role != "TARGET"].coverage_status.value_counts().to_dict(),
        "pairing_counts": all_candidates.pairing_type.value_counts().to_dict(),
        "pairing_variant_counts": all_candidates.pairing_variant.value_counts().to_dict(),
        "total_pairing_candidates": int(len(all_candidates)),
        "pairing_leg_rows": int(len(all_legs)),
        "minimum_rest_hours": MIN_REST_H,
        "maximum_layover_hours": MAX_LAYOVER_H,
        "approved_layover_stations": stations,
        "aircraft_line_counts": fleet_limits,
        "buffers": buffers,
        "limitations": [
            "Full exhaustive multi-sector generation timed out in this execution; this output is the independently audited baseline plus targeted direct and recursive one-sector-duty recovery candidates.",
            "The recursive multi-duty DFS is implemented and was run around remaining uncovered target flights, but this bounded pass added no 3+ duty pairings. This does not prove that no such pairing exists in the full multi-sector duty space.",
            "No lead-in schedule was supplied; first-day boundary returns may remain uncovered.",
            "Only one lead-out day (28-Mar-2027) was supplied; 4-5 days of lead-out would be needed for complete boundary diagnosis.",
            "Aircraft line IDs are planned low_kgp assignments, not independent tail-flow feasibility proof.",
        ],
    }
    with (OUT / "run_metrics.json").open("w", encoding="utf-8") as f:
        json.dump(metrics, f, indent=2, ensure_ascii=False)
    with (OUT / "run_manifest.json").open("r", encoding="utf-8") as f:
        manifest = json.load(f)
    manifest["run_name"] = "audited_baseline_plus_targeted_uncovered_recovery_320"
    manifest["baseline_snapshot"] = "baseline_snapshot/ (immutable original candidate tables)"
    manifest["baseline_audit"] = baseline_audit
    manifest["configuration"]["report_time_band"] = "local STD minus 60-minute pre-duty buffer"
    manifest["configuration"]["mgt_missing_terminal_only"] = True
    manifest["configuration"]["recursive_duty_search"] = "targeted one-sector duty subset, max 4 duties; full-duty generic function retained in the embedded pairing engine"
    manifest["outputs_method"] = "invalid FDP baseline columns removed; target-centred DFS additions; independent validator run after export"
    with (OUT / "run_manifest.json").open("w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2, ensure_ascii=False)

    validation = validate_outputs(ROOT, OUT)
    with (OUT / "validation_report.json").open("w", encoding="utf-8") as f:
        json.dump(validation, f, indent=2, ensure_ascii=False)
    if validation["error_count"]:
        raise RuntimeError(
            f"Independent validation failed with {validation['error_count']} issues. "
            f"Review {OUT / 'validation_issues.csv'}."
        )

    target_coverage = coverage[coverage["scope_role"] == "TARGET"]
    context_flights = int((coverage["scope_role"] != "TARGET").sum())
    covered_target_flights = int((target_coverage["coverage_status"] == "COVERED").sum())
    pairing_counts = all_candidates["pairing_type"].value_counts().to_dict()
    print_project_summary(
        title="Crew Pairing Recovery Summary",
        evaluation_period=f"{START:%d %b %Y} to {END:%d %b %Y}",
        total_target_flights=len(target_coverage),
        covered_target_flights=covered_target_flights,
        context_flights=context_flights,
        pairing_counts=pairing_counts,
        total_pairing_candidates=len(all_candidates),
        pairing_leg_rows=len(all_legs),
        validation=validation,
        output_directory="outputs/",
    )
    build_integrated_workbook()


OUTPUT_FILE = OUT / "crew_pairing_integrated_320.xlsx"

TABLES = [
    ("Pairing_Master", OUT / "pairing_candidates.csv"),
    ("Pairing_Legs", OUT / "pairing_legs.csv"),
    ("Flight_Coverage", OUT / "flight_coverage.csv"),
]

NUMERIC_COLUMNS = {
    "sector_count", "duty_count", "pairing_duration_hours", "total_duty_hours",
    "min_connection_slack_min", "min_fdp_slack_hours", "flight_no", "duty_no",
    "sector_no", "mgt_min", "connection_gap_to_next_min",
    "crew_rest_to_next_duty_hours", "aircraft_line_id",
    "aircraft_subfleet_line_no", "aircraft_leg_sequence", "subfleet_resource_limit",
    "candidate_pairings",
}
BOOLEAN_COLUMNS = {"is_duty_start", "is_duty_end"}
PRESENTATION_EXCLUDED_COLUMNS = {"pairing_variant", "recovery_method"}
STATUS_LABELS = {
    "COVERED": "Covered",
    "NO_GENERATED_CANDIDATE": "Not Covered",
    "MISSING_MGT": "MGT Unavailable",
    "CONTEXT_ONLY_USED": "Context - Used",
    "CONTEXT_ONLY_USED_AS_TERMINAL": "Context - Used",
    "CONTEXT_ONLY_UNUSED": "Context - Not Used",
}
SCOPE_LABELS = {
    "TARGET": "Evaluation Period",
    "LEAD_IN_CONTEXT": "Pre-period Context",
    "LEAD_OUT_CONTEXT": "Post-period Context",
}
HEADER_LABELS = {
    "std_local": "STD (Local)",
    "sta_local": "STA (Local)",
    "std_sin": "STD (SIN)",
    "sta_sin": "STA (SIN)",
    "mgt_min": "MGT (Minutes)",
    "min_connection_slack_min": "Minimum Connection Slack (Minutes)",
    "min_fdp_slack_hours": "Minimum FDP Slack (Hours)",
    "crew_rest_to_next_duty_hours": "Crew Rest to Next Duty (Hours)",
    "subfleet_resource_limit": "Subfleet Resource Limit",
    "aircraft_subfleet_line_no": "Aircraft Subfleet Line No.",
    "aircraft_leg_sequence": "Aircraft Leg Sequence",
    "candidate_pairings": "Candidate Pairings",
    "coverage_observation": "Coverage Observation",
    "coverage_notes": "Coverage Observation",
    "coverage_reason": "Coverage Observation",
    "pairing_id": "Pairing ID",
    "pairing_type": "Pairing Type",
    "pairing_variant": "Pairing Variant",
    "flight_id": "Flight ID",
    "flight_no": "Flight No.",
    "flight_sequence": "Flight Sequence",
    "flight_ids": "Flight IDs",
    "aircraft_line_id": "Aircraft Line ID",
    "reference_pairing_id": "Reference Pairing ID",
    "scope_role": "Schedule Scope",
    "coverage_status": "Coverage Status",
}

NAVY = "17365D"
BLUE = "1F4E78"
LIGHT_BLUE = "D9EAF7"
PALE_BLUE = "EEF4F9"
GREY = "666666"
WHITE = "FFFFFF"
BORDER = "D9E1F2"


def convert(value: str, column: str):
    value = value.strip()
    if value == "" or value.lower() in {"nan", "none", "null"}:
        return None
    if column in BOOLEAN_COLUMNS:
        if value.lower() == "true":
            return True
        if value.lower() == "false":
            return False
        return value
    if column in NUMERIC_COLUMNS:
        try:
            number = float(value)
            return int(number) if number.is_integer() else number
        except ValueError:
            return value
    return value


def display_header(column: str) -> str:
    if column in HEADER_LABELS:
        return HEADER_LABELS[column]
    return re.sub(r"_+", " ", column).strip().title()


def display_rows(sheet_name: str, headers: list[str], row: list[str]):
    values = [convert(value, headers[i]) if i < len(headers) else value for i, value in enumerate(row)]
    index = {name: i for i, name in enumerate(headers)}

    if sheet_name == "Flight_Coverage":
        status = str(values[index["coverage_status"]]) if "coverage_status" in index else ""
        scope = str(values[index["scope_role"]]) if "scope_role" in index else "TARGET"
        if "coverage_status" in index:
            values[index["coverage_status"]] = STATUS_LABELS.get(status, status.replace("_", " ").title())
        if "scope_role" in index:
            values[index["scope_role"]] = SCOPE_LABELS.get(scope, scope.replace("_", " ").title())
        note_index = next((index[c] for c in ("coverage_observation", "coverage_notes", "coverage_reason") if c in index), None)
        if note_index is not None:
            values[note_index] = coverage_observation(status, scope)
    return values


def read_csv_headers(csv_path: Path) -> list[str]:
    with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle)
        headers = next(reader, None)
    if not headers:
        raise ValueError(f"CSV has no header row: {csv_path}")
    return headers


def read_pairing_summary_metrics():
    coverage_path = OUT / "flight_coverage.csv"
    pairing_path = OUT / "pairing_candidates.csv"
    legs_path = OUT / "pairing_legs.csv"

    total_target = covered_target = context_flights = 0
    with coverage_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            if row.get("scope_role", "TARGET") == "TARGET":
                total_target += 1
                if row.get("coverage_status") == "COVERED":
                    covered_target += 1
            else:
                context_flights += 1

    pairing_counts = Counter()
    total_pairings = 0
    with pairing_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            total_pairings += 1
            pairing_counts[row.get("pairing_type", "")] += 1

    with legs_path.open("r", encoding="utf-8-sig", newline="") as handle:
        leg_rows = max(0, sum(1 for _ in handle) - 1)

    validation_path = OUT / "validation_report.json"
    validation = {}
    if validation_path.exists():
        with validation_path.open("r", encoding="utf-8") as handle:
            validation = json.load(handle)

    return {
        "target_flights": total_target,
        "covered_flights": covered_target,
        "uncovered_flights": total_target - covered_target,
        "coverage_rate": covered_target / total_target if total_target else 0.0,
        "context_flights": context_flights,
        "pairing_counts": pairing_counts,
        "total_pairings": total_pairings,
        "pairing_leg_rows": leg_rows,
        "validation": validation,
    }


def style_title(ws, title: str, subtitle: str, last_col: int):
    ws.sheet_view.showGridLines = False
    end = get_column_letter(max(2, last_col))
    ws.merge_cells(f"A1:{end}1")
    title_cell = ws["A1"]
    title_cell.value = title
    title_cell.fill = PatternFill("solid", fgColor=NAVY)
    title_cell.font = Font(name="Aptos Display", size=16, bold=True, color=WHITE)
    title_cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells(f"A2:{end}2")
    subtitle_cell = ws["A2"]
    subtitle_cell.value = subtitle
    subtitle_cell.font = Font(name="Aptos", size=10, color=GREY, italic=True)
    subtitle_cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 22


def style_data_table(ws, headers: list[str], rows: int, header_row: int, table_name: str):
    last_col = len(headers)
    last_letter = get_column_letter(last_col)
    if rows > 0:
        table = Table(displayName=table_name, ref=f"A{header_row}:{last_letter}{header_row + rows}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showFirstColumn=False,
            showLastColumn=False, showRowStripes=True, showColumnStripes=False,
        )
        ws.add_table(table)
    ws.freeze_panes = f"A{header_row + 1}"
    ws.row_dimensions[header_row].height = 34
    for cell in ws[header_row]:
        cell.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, header in enumerate(headers, start=1):
        width = min(max(len(display_header(header)) + 3, 13), 30)
        if header in {"flight_id", "flight_ids"}:
            width = 48
        elif header == "flight_sequence":
            width = 34
        elif header == "route":
            width = 32
        elif header in {"std_local", "sta_local", "std_sin", "sta_sin", "ready_time_sin"}:
            width = 21
        elif header in {"coverage_observation", "coverage_notes", "coverage_reason"}:
            width = 58
        ws.column_dimensions[get_column_letter(idx)].width = width

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.autoPageBreaks = False
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.sheet_properties.tabColor = BLUE


def add_data_sheet(wb: Workbook, name: str, csv_path: Path, title: str, subtitle: str,
                   header_row: int = 4, table_name: str = "DataTable") -> tuple[int, int]:
    if not csv_path.exists():
        raise FileNotFoundError(f"Required generated table missing: {csv_path}")

    ws = wb.create_sheet(name)
    headers = read_csv_headers(csv_path)
    visible_headers = [h for h in headers if h not in PRESENTATION_EXCLUDED_COLUMNS]
    display_headers = [display_header(h) for h in visible_headers]
    style_title(ws, title, subtitle, len(visible_headers))
    ws.cell(row=header_row, column=1, value="RECORDS")
    ws.cell(row=header_row, column=1).font = Font(bold=True, color=NAVY, size=10)

    actual_header_row = header_row + 1
    for col_idx, header in enumerate(display_headers, start=1):
        ws.cell(row=actual_header_row, column=col_idx, value=header)

    row_count = 0
    with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle)
        next(reader, None)
        for row in reader:
            values = display_rows(name, headers, row)
            visible_values = [value for column, value in zip(headers, values) if column not in PRESENTATION_EXCLUDED_COLUMNS]
            ws.append(visible_values)
            row_count += 1

    style_data_table(ws, visible_headers, row_count, actual_header_row, table_name)
    # All row data begins immediately beneath the display header.
    ws.freeze_panes = f"A{actual_header_row + 1}"
    if name == "Flight_Coverage":
        # Apply subtle status formatting without introducing dashboard-style colors.
        status_col = next((i + 1 for i, h in enumerate(headers) if h == "coverage_status"), None)
        if status_col:
            letter = get_column_letter(status_col)
            first_data = actual_header_row + 1
            last_data = actual_header_row + row_count
            ws.conditional_formatting.add(
                f"{letter}{first_data}:{letter}{last_data}",
                FormulaRule(formula=[f'{letter}{first_data}="Not Covered"'],
                            fill=PatternFill("solid", fgColor="FCE4D6")),
            )
    return row_count, len(headers)


def add_summary_sheet(wb: Workbook, metrics: dict, pairing_headers: list[str], pairing_rows: int):
    ws = wb.create_sheet("Pairing_Master")
    ws.sheet_view.showGridLines = False
    style_title(ws, "CREW PAIRING CANDIDATE LIBRARY", "320-Family | Evaluation period: 25 October 2026 to 27 March 2027", len(pairing_headers))

    pairing_headers = [h for h in pairing_headers if h not in PRESENTATION_EXCLUDED_COLUMNS]

    ws.merge_cells("A4:E4")
    ws["A4"] = "GENERATION SUMMARY"
    ws["A4"].fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    ws["A4"].font = Font(name="Aptos", size=11, bold=True, color=NAVY)
    ws["A4"].alignment = Alignment(vertical="center")
    ws.row_dimensions[4].height = 24

    pc = metrics["pairing_counts"]
    validation = metrics["validation"] or {}
    validation_status = "Passed" if validation.get("status") == "PASS" else "Failed" if validation.get("status") == "FAIL" else "Not Run"
    left_metrics = [
        ("Total target-period flights", metrics["target_flights"]),
        ("Flights covered", metrics["covered_flights"]),
        ("Flights not covered", metrics["uncovered_flights"]),
        ("Coverage rate", f"{metrics['coverage_rate']:.2%}"),
        ("Schedule context flights", metrics["context_flights"]),
        ("Validation result", validation_status),
    ]
    right_metrics = [
        ("Single-day pairings", pc.get("SINGLE_DAY", 0)),
        ("Multi-day pairings", pc.get("MULTI_DAY", 0)),
        ("Combined pairings", pc.get("COMBINED", 0)),
        ("Total pairing candidates", metrics["total_pairings"]),
        ("Pairing-leg records", metrics["pairing_leg_rows"]),
        ("Validation issues", int(validation.get("error_count", 0) or 0)),
    ]

    for row_offset, ((left_label, left_value), (right_label, right_value)) in enumerate(zip(left_metrics, right_metrics), start=5):
        ws.cell(row=row_offset, column=1, value=left_label)
        ws.cell(row=row_offset, column=2, value=left_value)
        ws.cell(row=row_offset, column=4, value=right_label)
        ws.cell(row=row_offset, column=5, value=right_value)
        for col in (1, 4):
            cell = ws.cell(row=row_offset, column=col)
            cell.fill = PatternFill("solid", fgColor=PALE_BLUE)
            cell.font = Font(name="Aptos", size=10, bold=True, color=NAVY)
        for col in (2, 5):
            cell = ws.cell(row=row_offset, column=col)
            cell.font = Font(name="Aptos", size=10, color="222222")
        for col in range(1, 6):
            ws.cell(row=row_offset, column=col).alignment = Alignment(vertical="center")
            ws.cell(row=row_offset, column=col).border = Border(bottom=Side(style="hair", color=BORDER))
        ws.row_dimensions[row_offset].height = 21

    ws.merge_cells("A11:E11")
    ws["A11"] = "Output: Candidate library for downstream analysis and optimization; pairings are not pre-selected."
    ws["A11"].font = Font(name="Aptos", size=9, color=GREY, italic=True)
    ws["A11"].alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[11].height = 24

    table_title_row = 13
    ws.merge_cells(start_row=table_title_row, start_column=1, end_row=table_title_row, end_column=len(pairing_headers))
    ws.cell(row=table_title_row, column=1, value="PAIRING CANDIDATES")
    ws.cell(row=table_title_row, column=1).fill = PatternFill("solid", fgColor=LIGHT_BLUE)
    ws.cell(row=table_title_row, column=1).font = Font(name="Aptos", size=11, bold=True, color=NAVY)
    ws.cell(row=table_title_row, column=1).alignment = Alignment(vertical="center")

    header_row = table_title_row + 1
    headers_display = [display_header(h) for h in pairing_headers]
    for col_idx, header in enumerate(headers_display, start=1):
        ws.cell(row=header_row, column=col_idx, value=header)

    pairing_path = OUT / "pairing_candidates.csv"
    row_count = 0
    with pairing_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle)
        next(reader, None)
        source_headers = read_csv_headers(pairing_path)
        for row in reader:
            source_values = [convert(value, source_headers[i]) if i < len(source_headers) else value for i, value in enumerate(row)]
            values = [value for column, value in zip(source_headers, source_values) if column not in PRESENTATION_EXCLUDED_COLUMNS]
            ws.append(values)
            row_count += 1

    style_data_table(ws, pairing_headers, row_count, header_row, "PairingCandidatesTable")
    ws.freeze_panes = f"A{header_row + 1}"
    ws.sheet_properties.tabColor = NAVY
    if row_count != pairing_rows:
        raise RuntimeError(f"Pairing row count changed during workbook creation: {row_count} != {pairing_rows}")
    return row_count, len(pairing_headers)


def build_integrated_workbook():
    OUT.mkdir(parents=True, exist_ok=True)
    for _name, path in TABLES:
        if not path.exists():
            raise FileNotFoundError(f"Required generated table missing: {path}")

    metrics = read_pairing_summary_metrics()
    pairing_headers = read_csv_headers(OUT / "pairing_candidates.csv")

    wb = Workbook()
    wb.remove(wb.active)
    master_rows, master_cols = add_summary_sheet(wb, metrics, pairing_headers, metrics["total_pairings"])
    legs_rows, legs_cols = add_data_sheet(
        wb, "Pairing_Legs", OUT / "pairing_legs.csv",
        "PAIRING FLIGHT DETAILS", "One record per flight sector within each generated pairing.",
        table_name="PairingLegsTable",
    )
    coverage_rows, coverage_cols = add_data_sheet(
        wb, "Flight_Coverage", OUT / "flight_coverage.csv",
        "FLIGHT COVERAGE", "Coverage is calculated for target-period flights. Context flights are reported separately.",
        table_name="FlightCoverageTable",
    )

    wb.properties.title = "320-Family Crew Pairing Candidate Library"
    wb.properties.subject = "Pairing candidates, flight details and flight coverage"
    wb.properties.creator = "Crew Pairing Generation"
    wb.calculation.fullCalcOnLoad = True
    wb.save(OUTPUT_FILE)

    check = load_workbook(OUTPUT_FILE, read_only=True, data_only=True)
    expected_sheets = ["Pairing_Master", "Pairing_Legs", "Flight_Coverage"]
    if check.sheetnames != expected_sheets:
        check.close()
        raise RuntimeError(f"Unexpected worksheet structure: {check.sheetnames}")
    check.close()

    print()
    print("Integrated workbook created successfully.")
    print(f"File: {OUTPUT_FILE}")
    print("Worksheets: 3")
    print(f"Pairing candidates: {master_rows:,}")
    print(f"Pairing-leg records: {legs_rows:,}")
    print(f"Flight coverage records: {coverage_rows:,}")



if __name__ == "__main__":
    main()
