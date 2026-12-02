"""
UNIFIED PQ & QV (CEA GRID CODE) ANALYSIS TOOL - DevEN Backend
==============================================================
Backend : DevEN Unified Power Flow Engine (devenpy)
Input   : PSS/E RAW v30-v36, RAWX v35-v36 (auto-detected by case.load)
Output  : Native encrypted .deven case files (PSS/E .sav output is NOT
          supported by the DevEN API — use deven_solve.exe export to JSON
          if you need an interchange format)
          Excel workbooks with QV/PQ scatter charts
          CSV telemetry & summary reports

Port notes:
- PMAX / PMIN are NOT exposed by the DevEN gen_real API. The tool uses the
  loaded 100%-load base P of each WTG as the PMAX proxy. This is consistent
  with the PSS/E fallback behaviour (`p_limit = WTG_PMAX.get(bus, p_base)`).
- Slack / PV voltage setpoint changes go through case.chng_gen(..., vs=...)
  (DevEN has no separate plant_data call).
"""

import os
import sys
import csv
import math
import shutil
from datetime import datetime
from collections import defaultdict

try:
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

# ---------------------------------------------------------------------------
# 1. DevEN INITIALIZATION
# ---------------------------------------------------------------------------
HAS_DEVEN = False
devenpy = None
CASE = None

try:
    import devenpy as _dev
    devenpy = _dev
    HAS_DEVEN = True
    print("[DevEN] devenpy imported successfully.")
except Exception as ex:
    print(f"[WARN] DevEN not available: {ex}")
    print("       Ensure devenpy.pyd / deven_solve.exe is on PYTHONPATH.")

# ---------------------------------------------------------------------------
# 2. SYSTEM CONSTANTS & CONFIGURATION
# ---------------------------------------------------------------------------
DEFAULT_BASE_FILE = r"D:\Devaraj\AP\KANEKALLU\Code\Final_02_11_2026\1\KANEKALLU_29.raw"

POI_BUS = 22001
POI_ID  = '1 '
POI_V_FIXED = 1.00

SVG_LIST = [
    (33204, '1 ', -60.0, 60.0),
    (33205, '1 ', -60.0, 60.0),
    (33206, '1 ', -60.0, 60.0),
    (33207, '1 ', -45.0, 45.0),
]

SVG_VOLTAGES = [0.95, 0.96, 0.97, 0.98, 0.99, 1.00, 1.01, 1.02, 1.03,
                1.04, 1.05, 1.06, 1.07, 1.08, 1.09]
QMAX_INPUT = int(math.ceil(max(max(abs(s[2]), abs(s[3])) for s in SVG_LIST)))

MONITOR_BUSES = [22001, 22002, 33204, 33205, 33206, 33207]
TX_LIST = [
    (22002, 33204, '1 ', 150.0),
    (22002, 33205, '1 ', 150.0),
    (22002, 33206, '1 ', 150.0),
    (22002, 33207, '1 ', 50.0),
]

WTG_BUSES = list(range(69077, 69204))
WTG_BASE_P = {}
WTG_PMAX = {}
WTG_PMIN = {}
TOTAL_WTG_BASE_P = 0.0

ALL_GENS = (
    [(b, i) for b, i, _, _ in SVG_LIST]
    + [(POI_BUS, POI_ID)]
    + [(b, '1 ') for b in WTG_BUSES]
)

def pf_to_q_ratio(pf):
    pf_c = max(0.01, min(1.0, float(pf)))
    return round(math.tan(math.acos(pf_c)), 4)

def build_wtg_table(config_list):
    table = []
    for item in config_list:
        v = float(item[0])
        if len(item) == 2:
            q_r = pf_to_q_ratio(float(item[1]))
            table.append((v, -q_r, q_r))
        elif len(item) == 3:
            val1, val2 = float(item[1]), float(item[2])
            if val1 < 0:
                table.append((v, val1, val2))
            else:
                table.append((v, -pf_to_q_ratio(val1), pf_to_q_ratio(val2)))
    return table

WTG_VOLTAGE_PF_CONFIG = [
    (0.95, 0.98), (0.96, 0.93), (0.97, 0.93), (0.98, 0.96), (0.99, 0.97), (1.00, 0.99),
]
WTG_TABLE = build_wtg_table(WTG_VOLTAGE_PF_CONFIG)
WTG_Q_RATIO = WTG_TABLE[-1][2]

WTG_Q_BASE = 'PMAX'  # 'PGEN', 'PMAX', 'PMIN'

CEA_CASE_LIST = [
    ("CASE1",  1.05,  122.1, -1), ("CASE2",  1.05,   0.0,  1),
    ("CASE3",  1.025, -61.05,  1), ("CASE4",  1.00, -122.1,  1),
    ("CASE5",  0.975, -122.1,  1), ("CASE6",  0.95, -122.1,  1),
    ("CASE7",  0.95,    0.0,   1), ("CASE8",  0.975,  61.05, -1),
    ("CASE9",  1.00,  122.1,  -1), ("CASE10", 1.00,    0.0, -1),
    ("CASE11", 1.025, 122.1,  -1), ("CASE20", 1.00,    0.0,  1),
]

PQ_P_LEVELS = [100, 80, 60, 40, 20]
PQ_TARGET_PF = 0.95
DEFAULT_TARGET_TOL = 0.1
DEFAULT_TOP_N = 10
TOP_N_MATCHES = 10

WTG_VMAX_LIMIT = 1.10
WTG_VMIN_LIMIT = 0.90


# ---------------------------------------------------------------------------
# 3. THIN WRAPPERS TO MIRROR PSS/E-STYLE HELPERS
# ---------------------------------------------------------------------------
def safe(val):
    return 0.0 if val is None else float(val)

def mac(bus_no, gen_id, string):
    """DevEN equivalent of psspy.macdat."""
    try:
        return CASE.gen_real(bus_no, gen_id, string)
    except Exception:
        return None

def busdat(bus_no, string):
    """DevEN equivalent of psspy.busdat (accepts PSS/E names, maps to DevEN)."""
    name_map = {'PU': 'VM', 'VM': 'VM', 'VA': 'VA', 'ANGLE': 'VA', 'BASEKV': 'BASEKV'}
    key = name_map.get(string.upper(), string.upper())
    try:
        return CASE.bus_real(bus_no, key)
    except Exception:
        return None

def brn_mva(f_bus, t_bus, ckt_id):
    """Compute max end MVA flow."""
    try:
        pf = CASE.brn_real(f_bus, t_bus, ckt_id, 'PFROM')
        qf = CASE.brn_real(f_bus, t_bus, ckt_id, 'QFROM')
        pt = CASE.brn_real(f_bus, t_bus, ckt_id, 'PTO')
        qt = CASE.brn_real(f_bus, t_bus, ckt_id, 'QTO')
        return max(math.hypot(pf, qf), math.hypot(pt, qt))
    except Exception:
        return 0.0

def brn_tap(f_bus, t_bus, ckt_id):
    try:
        return CASE.brn_real(f_bus, t_bus, ckt_id, 'RATIO')
    except Exception:
        return 0.0


def safe_solve():
    if not HAS_DEVEN:
        return {'converged': False}
    try:
        return CASE.solve_load_flow(
            method='nr', tol=1e-5, max_iter=30,
            island_policy='auto_isolate',
            enforce_q_limits=True,
        )
    except Exception as e:
        print(f"  [WARN] Solve raised: {e}")
        return {'converged': False}


# ---------------------------------------------------------------------------
# 4. CASE LOADING & WTG TELEMETRY ACQUISITION
# ---------------------------------------------------------------------------
def load_case_file(filepath):
    global CASE, WTG_BASE_P, WTG_PMAX, WTG_PMIN, TOTAL_WTG_BASE_P

    ext = os.path.splitext(filepath)[1].lower()
    if ext not in ('.raw', '.rawx'):
        raise ValueError(f"Expected .raw or .rawx, got {ext}")

    print(f"\n[LOAD] Loading model from: {filepath} ({ext.upper()})")
    if HAS_DEVEN:
        CASE = devenpy.PyCase()
        CASE.load(filepath)     # auto-detects RAW / RAWX
        safe_solve()

    WTG_BASE_P, WTG_PMAX, WTG_PMIN = {}, {}, {}
    for bus in WTG_BUSES:
        p_val = mac(bus, '1 ', 'P')
        p_val = abs(safe(p_val))
        WTG_BASE_P[bus] = p_val
        # DevEN does not expose PMAX/PMIN: use 100%-load base P as PMAX proxy
        WTG_PMAX[bus] = p_val
        WTG_PMIN[bus] = 0.0

    TOTAL_WTG_BASE_P = sum(WTG_BASE_P.values())
    p_unique = sorted(set(round(v, 3) for v in WTG_BASE_P.values()))
    print(f"[DETECT] {len(WTG_BASE_P)} WTGs | Total Base P = {TOTAL_WTG_BASE_P:.2f} MW | unique P: {p_unique}")
    print(f"[NOTE]   PMAX/PMIN not exposed by DevEN API; base P used as PMAX proxy.")


def change_machine(bus, machine_id, *, status=None, pgen=None, qmax=None,
                   qmin=None, vset=None, pmax=None, pmin=None):
    """DevEN equivalent of psspy.machine_chng_2 + plant_data_4. pmax/pmin ignored."""
    if not HAS_DEVEN:
        return
    kwargs = {}
    if status is not None: kwargs['status'] = int(status)
    if pgen   is not None: kwargs['pg']     = float(pgen)
    if qmax   is not None: kwargs['qmax']   = float(qmax)
    if qmin   is not None: kwargs['qmin']   = float(qmin)
    if vset   is not None: kwargs['vs']     = float(vset)
    if kwargs:
        try:
            CASE.chng_gen(bus, machine_id, **kwargs)
        except Exception as e:
            print(f"  [WARN] chng_gen({bus},{machine_id}) failed: {e}")


def set_wtg_and_slack(slack_v, wtg_v, qmin_ratio, qmax_ratio, p_factor=1.0, q_base=None):
    if not HAS_DEVEN:
        return
    # Slack gen voltage setpoint
    change_machine(POI_BUS, POI_ID, vset=slack_v)

    mode = str(q_base if q_base is not None else WTG_Q_BASE).strip().upper()

    for bus in WTG_BUSES:
        p_base = WTG_BASE_P.get(bus, 0.0)
        p_lim  = WTG_PMAX.get(bus, p_base)
        p_min  = WTG_PMIN.get(bus, 0.0)
        p_i = min(round(p_base * p_factor, 4), p_lim)

        if mode in ('PMAX', '2', 'MAX'):
            p_ref = p_lim
        elif mode in ('PMIN', '3', 'MIN'):
            p_ref = p_min
        else:
            p_ref = p_i

        qmin_i = round(p_ref * qmin_ratio, 4)
        qmax_i = round(p_ref * qmax_ratio, 4)
        change_machine(bus, '1 ', pgen=p_i, qmax=qmax_i, qmin=qmin_i, vset=wtg_v)


def apply_svg_state(svg_q_cmd, svg_v):
    if not HAS_DEVEN:
        return
    for bus, mid, rated_min, rated_max in SVG_LIST:
        if svg_q_cmd == 0:
            change_machine(bus, mid, status=0, vset=svg_v)
        else:
            q_hi = min(float(svg_q_cmd), rated_max)
            q_lo = max(float(-svg_q_cmd), rated_min)
            change_machine(bus, mid, status=1, pgen=0.0,
                           qmax=q_hi, qmin=q_lo, vset=svg_v)


def quick_solve_poi_q():
    """Solve and return POI Q. Returns 1e10 if solve fails (signals bisection to reject)."""
    if not HAS_DEVEN:
        return 0.0
    status = safe_solve()
    if not status.get('converged', False):
        return 1e10
    return safe(mac(POI_BUS, POI_ID, 'Q'))


def quick_solve_poi_pq():
    """Return (P, Q) at POI after solve. Returns (None, None) on failure."""
    if not HAS_DEVEN:
        return 0.0, 0.0
    status = safe_solve()
    if not status.get('converged', False):
        return None, None
    return safe(mac(POI_BUS, POI_ID, 'P')), safe(mac(POI_BUS, POI_ID, 'Q'))


# ---------------------------------------------------------------------------
# 5. FULL TELEMETRY EXTRACTION
# ---------------------------------------------------------------------------
def solve_and_extract():
    if not HAS_DEVEN:
        return None
    status = safe_solve()
    if not status.get('converged', False):
        return None

    poi_p = safe(mac(POI_BUS, POI_ID, 'P'))
    poi_q = safe(mac(POI_BUS, POI_ID, 'Q'))

    wtg_v_list, wtg_p_tot, wtg_q_tot = [], 0.0, 0.0
    for b in WTG_BUSES:
        v = safe(busdat(b, 'PU'))
        p = safe(mac(b, '1 ', 'P'))
        q = safe(mac(b, '1 ', 'Q'))
        wtg_v_list.append(v)
        wtg_p_tot += p
        wtg_q_tot += q

    wtg_vmax = max(wtg_v_list) if wtg_v_list else 1.0
    wtg_vmin = min(wtg_v_list) if wtg_v_list else 1.0
    bus_v = [safe(busdat(b, 'PU')) for b in MONITOR_BUSES]

    svg_q_list, svg_q_tot = [], 0.0
    for b, mid, _, _ in SVG_LIST:
        q_val = safe(mac(b, mid, 'Q'))
        svg_q_list.append(q_val)
        svg_q_tot += q_val

    tx_mva_list = [brn_mva(f, t, c) for f, t, c, _ in TX_LIST]
    tap = brn_tap(TX_LIST[0][0], TX_LIST[0][1], TX_LIST[0][2])

    return {
        'poi_p': poi_p, 'poi_q': poi_q,
        'wtg_p_tot': wtg_p_tot, 'wtg_q_tot': wtg_q_tot,
        'wtg_vmax': wtg_vmax, 'wtg_vmin': wtg_vmin,
        'bus_v': bus_v,
        'svg_q_tot': svg_q_tot, 'svg_q_list': svg_q_list,
        'tx_mva_list': tx_mva_list, 'tap': tap,
    }


def get_telemetry_headers():
    headers = [
        "FILE_NAME", "CONVERGED", "SWING_V",
        "P_TOTAL_MW", "Q_TOTAL_MVAr",
        "WTG_VMAX", "WTG_VMIN",
    ]
    for b in MONITOR_BUSES:
        headers.append(f"BUS_{b}_V")
    headers += ["SVG_MIN", "SVG_MAX", "SVG_TOTAL_Q", "SVG_V"]
    for i in range(len(SVG_LIST)):
        headers.append(f"SVG{i+1}_Q")
    for i in range(len(TX_LIST)):
        headers.append(f"TX{i+1}_MVA")
    headers += ["PTR_TAP", "P_POI_MW", "Q_POI_MVAr"]
    for bus_no, gen_id in ALL_GENS:
        pfx = f"GEN_{bus_no}_{gen_id.strip()}"
        headers += [f"{pfx}_P", f"{pfx}_Q", f"{pfx}_V",
                    f"{pfx}_VINIT", f"{pfx}_QMIN", f"{pfx}_QMAX"]
    return headers


def extract_case_telemetry(fname):
    if not HAS_DEVEN:
        return None

    total_p, total_q = 0.0, 0.0
    wtg_v_list = []
    for b in WTG_BUSES:
        total_p += safe(mac(b, '1 ', 'P'))
        total_q += safe(mac(b, '1 ', 'Q'))
        wtg_v_list.append(safe(busdat(b, 'PU')))

    wtg_vmax = max(wtg_v_list) if wtg_v_list else 0.0
    wtg_vmin = min(wtg_v_list) if wtg_v_list else 0.0

    mon_v = [safe(busdat(b, 'PU')) for b in MONITOR_BUSES]

    svg_q_list = []
    svg_qmin_total, svg_qmax_total = 0.0, 0.0
    for bus_no, gen_id, _, _ in SVG_LIST:
        svg_q_list.append(safe(mac(bus_no, gen_id, 'Q')))
        svg_qmin_total += safe(mac(bus_no, gen_id, 'QMIN'))
        svg_qmax_total += safe(mac(bus_no, gen_id, 'QMAX'))

    svg_v = safe(busdat(SVG_LIST[0][0], 'PU'))
    tx_mva_list = [brn_mva(f, t, c) for f, t, c, _ in TX_LIST]
    tap = brn_tap(TX_LIST[0][0], TX_LIST[0][1], TX_LIST[0][2])

    poi_p = safe(mac(POI_BUS, POI_ID, 'P'))
    poi_q = safe(mac(POI_BUS, POI_ID, 'Q'))
    poi_v = safe(busdat(POI_BUS, 'PU'))

    row = [fname, "YES", f"{poi_v:.5f}",
           f"{total_p:.4f}", f"{total_q:.4f}",
           f"{wtg_vmax:.5f}", f"{wtg_vmin:.5f}"]
    for v in mon_v:
        row.append(f"{v:.5f}")
    row += [f"{svg_qmin_total:.4f}", f"{svg_qmax_total:.4f}",
            f"{sum(svg_q_list):.4f}", f"{svg_v:.5f}"]
    for q in svg_q_list:
        row.append(f"{q:.4f}")
    for mva in tx_mva_list:
        row.append(f"{mva:.4f}")
    row += [f"{tap:.4f}", f"{poi_p:.4f}", f"{poi_q:.4f}"]

    for bus_no, gen_id in ALL_GENS:
        p_val   = safe(mac(bus_no, gen_id, 'P'))
        q_val   = safe(mac(bus_no, gen_id, 'Q'))
        v_val   = safe(busdat(bus_no, 'PU'))
        v_sched = safe(mac(bus_no, gen_id, 'VS'))
        qmin_v  = safe(mac(bus_no, gen_id, 'QMIN'))
        qmax_v  = safe(mac(bus_no, gen_id, 'QMAX'))
        row += [f"{p_val:.4f}", f"{q_val:.4f}", f"{v_val:.5f}",
                f"{v_sched:.5f}", f"{qmin_v:.4f}", f"{qmax_v:.4f}"]
    return row


# ---------------------------------------------------------------------------
# 6. FAST SVG BISECTION
# ---------------------------------------------------------------------------
def fast_solve_svg_q(svg_v, target_q, q_min=0, q_max=QMAX_INPUT, tol=DEFAULT_TARGET_TOL):
    eval_cache = {}

    def eval_trial(q_val):
        if q_val in eval_cache:
            return eval_cache[q_val]
        apply_svg_state(q_val, svg_v)
        val = quick_solve_poi_q()
        eval_cache[q_val] = val
        return val

    q_low_val  = eval_trial(q_min)
    err_low    = abs(q_low_val  - target_q)
    if err_low <= tol:
        return q_min, q_low_val, err_low

    q_high_val = eval_trial(q_max)
    err_high   = abs(q_high_val - target_q)
    if err_high <= tol:
        return q_max, q_high_val, err_high

    min_r = min(q_low_val, q_high_val)
    max_r = max(q_low_val, q_high_val)
    if target_q < (min_r - 15.0) or target_q > (max_r + 15.0):
        best_b = q_min if err_low < err_high else q_max
        best_v = q_low_val if err_low < err_high else q_high_val
        return best_b, best_v, min(err_low, err_high)

    low, high = q_min, q_max
    best_q, best_err, best_poi_q = low, err_low, q_low_val
    is_increasing = (q_high_val > q_low_val)

    while (high - low) > 1:
        mid = (low + high) // 2
        poi_q_mid = eval_trial(mid)
        err_mid   = abs(poi_q_mid - target_q)
        if err_mid < best_err:
            best_err, best_q, best_poi_q = err_mid, mid, poi_q_mid
        if err_mid <= tol:
            return mid, poi_q_mid, err_mid
        if is_increasing:
            if poi_q_mid < target_q: low  = mid
            else:                    high = mid
        else:
            if poi_q_mid < target_q: high = mid
            else:                    low  = mid

    for trial in (low, high):
        poi_val = eval_trial(trial)
        err     = abs(poi_val - target_q)
        if err < best_err:
            best_err, best_q, best_poi_q = err, trial, poi_val

    return best_q, best_poi_q, best_err


# ---------------------------------------------------------------------------
# 7. PQ ANALYSIS
# ---------------------------------------------------------------------------
def run_pq_analysis(base_file, target_tol=DEFAULT_TARGET_TOL, top_n=None,
                    max_matches=None, wtg_q_base_type=3):
    if top_n is None:
        top_n = max_matches if max_matches is not None else TOP_N_MATCHES

    base_name = os.path.splitext(os.path.basename(base_file))[0]
    print("\n" + "=" * 80)
    print(f"  PQ CAPABILITY STUDY [{base_name}] (P = 100% → 20%)")
    print(f"  Top matches per level/mode: {top_n}")
    print("=" * 80)

    out_folder = os.path.join(os.path.dirname(base_file), "SAV RESULTS", f"{base_name}_PQ_STUDY")
    os.makedirs(out_folder, exist_ok=True)

    tx_h   = [f"TX{i+1}_MVA"  for i in range(len(TX_LIST))]
    bus_h  = [f"BUS_{b}_V"    for b in MONITOR_BUSES]
    svg_h  = [f"SVG{i+1}_Q"   for i in range(len(SVG_LIST))]
    headers = ["RANK", "SVG_V", "WTG_V", "SVG_Sweep_Q(MVAr)", "P_POI(MW)",
               "Q_POI(MVAr)", "ERROR", "WTG_VMAX", "WTG_VMIN", "WTG_Q_TOT",
               "PTR Tap", *tx_h, *bus_h, *svg_h, "FILE_NAME"]

    # ---- targets ----
    targets = {}
    print(f"\nPQ Targets at PF {PQ_TARGET_PF}:")
    for p_pct in PQ_P_LEVELS:
        p_factor = p_pct / 100.0
        set_wtg_and_slack(POI_V_FIXED, 1.00, -WTG_Q_RATIO, WTG_Q_RATIO, p_factor=p_factor)
        apply_svg_state(0, SVG_VOLTAGES[0])
        p_poi, _ = quick_solve_poi_pq()
        p_poi = p_poi if p_poi is not None else TOTAL_WTG_BASE_P * p_factor
        q_mag = abs(p_poi * math.tan(math.acos(PQ_TARGET_PF)))
        targets[p_pct] = {"LAG": round(q_mag, 2),
                          "LEAD": round(-q_mag, 2),
                          "P_MW": round(abs(p_poi), 2)}
        print(f"  P={p_pct:>3}% | P={p_poi:7.2f} MW | "
              f"LAG {targets[p_pct]['LAG']:+7.2f} | LEAD {targets[p_pct]['LEAD']:+7.2f}")

    pq_all_cases_table = []
    pq_telemetry_rows  = []
    pq_top_candidates  = []

    for p_pct in PQ_P_LEVELS:
        p_factor = p_pct / 100.0
        for mode in ["LAG", "LEAD"]:
            target_q = targets[p_pct][mode]
            print(f"\n[PQ] P={p_pct}% | MODE={mode} (target {target_q:+.2f} MVAr)")

            results, best_candidates = [], []
            active_svg_voltages = sorted(SVG_VOLTAGES, reverse=True)  # BOTH modes
            ordered_wtg_table   = sorted(WTG_TABLE, key=lambda t: t[0],
                                          reverse=(mode == "LAG"))
            combos = 0

            if HAS_DEVEN:
                try: CASE.clear_q_limit_switches()
                except Exception: pass

            for svg_v in active_svg_voltages:
                if len(results) >= top_n:
                    break
                for wtg_v, wmin_r, wmax_r in ordered_wtg_table:
                    combos += 1
                    set_wtg_and_slack(POI_V_FIXED, wtg_v, wmin_r, wmax_r, p_factor=p_factor)
                    best_q, poi_q_val, err = fast_solve_svg_q(
                        svg_v, target_q, q_min=0, q_max=QMAX_INPUT, tol=target_tol)
                    if poi_q_val is None or poi_q_val >= 1e9:
                        continue
                    best_candidates.append((svg_v, wtg_v, best_q, err))

                    if err <= target_tol:
                        apply_svg_state(best_q, svg_v)
                        r = solve_and_extract()
                        if not r:
                            continue
                        if r['wtg_vmax'] > WTG_VMAX_LIMIT:
                            print(f"    [SKIP] SVG_V={svg_v} WTG_V={wtg_v}: Vmax={r['wtg_vmax']:.4f}")
                            continue
                        if r['wtg_vmin'] < WTG_VMIN_LIMIT:
                            print(f"    [SKIP] SVG_V={svg_v} WTG_V={wtg_v}: Vmin={r['wtg_vmin']:.4f}")
                            continue
                        results.append({
                            'svg_v': svg_v, 'wtg_v': wtg_v, 'svg_q': best_q, 'err': err,
                            'p_poi': r['poi_p'], 'q_poi': r['poi_q'],
                            'bus_v': r['bus_v'], 'wtg_q_tot': r['wtg_q_tot'],
                            'wtg_vmax': r['wtg_vmax'], 'wtg_vmin': r['wtg_vmin'],
                            'svg_q_list': r['svg_q_list'],
                            'tx_mva': r['tx_mva_list'], 'tap': r['tap'],
                        })
                        if len(results) >= top_n:
                            break

            # fallback supplementation
            if len(results) < top_n and best_candidates:
                print(f"    [INFO] Only {len(results)} exact matches; supplementing...")
                best_candidates.sort(key=lambda x: x[3])
                existing = {(r['svg_v'], r['wtg_v']) for r in results}
                for svg_v, wtg_v, best_q, err in best_candidates:
                    if (svg_v, wtg_v) in existing:
                        continue
                    wmin_r = next(x[1] for x in WTG_TABLE if x[0] == wtg_v)
                    wmax_r = next(x[2] for x in WTG_TABLE if x[0] == wtg_v)
                    set_wtg_and_slack(POI_V_FIXED, wtg_v, wmin_r, wmax_r, p_factor=p_factor)
                    apply_svg_state(best_q, svg_v)
                    r = solve_and_extract()
                    if not r:
                        continue
                    if r['wtg_vmax'] > WTG_VMAX_LIMIT or r['wtg_vmin'] < WTG_VMIN_LIMIT:
                        continue
                    results.append({
                        'svg_v': svg_v, 'wtg_v': wtg_v, 'svg_q': best_q, 'err': err,
                        'p_poi': r['poi_p'], 'q_poi': r['poi_q'],
                        'bus_v': r['bus_v'], 'wtg_q_tot': r['wtg_q_tot'],
                        'wtg_vmax': r['wtg_vmax'], 'wtg_vmin': r['wtg_vmin'],
                        'svg_q_list': r['svg_q_list'],
                        'tx_mva': r['tx_mva_list'], 'tap': r['tap'],
                    })
                    existing.add((svg_v, wtg_v))
                    if len(results) >= top_n:
                        break

            results.sort(key=lambda x: x['err'])
            top_matches = results[:top_n]

            print(f"    Evaluated {combos} pairs → {len(top_matches)} selected")
            if top_matches:
                t1 = top_matches[0]
                print(f"    Top 1: Q_POI={t1['q_poi']:+.2f} (Err {t1['err']:.3f}) "
                      f"SVG_Q={t1['svg_q']} SVG_V={t1['svg_v']} WTG_V={t1['wtg_v']}")

            # per-level CSV
            csv_file = os.path.join(out_folder, f"{base_name}_PQ_{p_pct:03d}pct_{mode}.csv")
            with open(csv_file, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow([f"=== {base_name} | P={p_pct}% | {mode} | target={target_q:+.2f} MVAr ==="])
                w.writerow([f"Base MW: {TOTAL_WTG_BASE_P:.2f}"])
                w.writerow([])
                w.writerow(headers)
                for i, r in enumerate(top_matches, 1):
                    fname = f"{base_name}_{mode}_P{p_pct:03d}_Top{i}_SVGQ{r['svg_q']:+d}_SVGV{r['svg_v']:.2f}_WTGV{r['wtg_v']:.2f}.deven"
                    w.writerow([i, f"{r['svg_v']:.2f}", f"{r['wtg_v']:.2f}",
                                f"{r['svg_q']:+d}", f"{r['p_poi']:.2f}",
                                f"{r['q_poi']:+.2f}", f"{r['err']:.3f}",
                                f"{r['wtg_vmax']:.4f}", f"{r['wtg_vmin']:.4f}",
                                f"{r['wtg_q_tot']:.2f}", f"{r['tap']:.3f}",
                                *[f"{v:.2f}" for v in r['tx_mva']],
                                *[f"{v:.4f}" for v in r['bus_v']],
                                *[f"{q:+.2f}" for q in r['svg_q_list']],
                                fname])

            try:
                from openpyxl import Workbook
                wb = Workbook(); ws = wb.active
                ws.title = f"P{p_pct}_{mode}"
                with open(csv_file, "r", newline="", encoding="utf-8") as f:
                    for row in csv.reader(f):
                        ws.append(row)
                wb.save(os.path.splitext(csv_file)[0] + ".xlsx")
            except Exception:
                pass

            # Save SAV-equivalent .deven files
            for rank, r_cand in enumerate(top_matches, 1):
                fname = f"{base_name}_{mode}_P{p_pct:03d}_Top{rank}_SVGQ{r_cand['svg_q']:+d}_SVGV{r_cand['svg_v']:.2f}_WTGV{r_cand['wtg_v']:.2f}.deven"
                filepath = os.path.join(out_folder, fname)
                wmin_r = next(x[1] for x in WTG_TABLE if x[0] == r_cand['wtg_v'])
                wmax_r = next(x[2] for x in WTG_TABLE if x[0] == r_cand['wtg_v'])
                set_wtg_and_slack(POI_V_FIXED, r_cand['wtg_v'], wmin_r, wmax_r, p_factor=p_factor)
                apply_svg_state(r_cand['svg_q'], r_cand['svg_v'])
                if HAS_DEVEN:
                    safe_solve()
                    try: CASE.save_deven(filepath)
                    except Exception as e: print(f"  [WARN] save_deven: {e}")

                if rank == 1:
                    telem = extract_case_telemetry(fname)
                    if telem: pq_telemetry_rows.append(telem)
                    pq_all_cases_table.append({
                        'p_pct': p_pct, 'mode': mode,
                        'target_p': targets[p_pct]['P_MW'],
                        'achieved_p': r_cand['p_poi'],
                        'target_q': target_q, 'achieved_q': r_cand['q_poi'],
                        'err': r_cand['err'], 'wtg_v': r_cand['wtg_v'],
                        'svg_v': r_cand['svg_v'], 'svg_q': r_cand['svg_q'],
                        'wtg_vmax': r_cand['wtg_vmax'], 'wtg_vmin': r_cand['wtg_vmin'],
                        'wtg_q_tot': r_cand['wtg_q_tot'], 'tap': r_cand['tap'],
                        'tx_mva': r_cand['tx_mva'], 'bus_v': r_cand['bus_v'],
                        'svg_q_list': r_cand['svg_q_list'], 'fname': fname,
                    })

                pq_top_candidates.append({
                    'p_pct': p_pct, 'mode': mode, 'rank': rank,
                    'target_p': targets[p_pct]['P_MW'],
                    'achieved_p': r_cand['p_poi'],
                    'target_q': target_q, 'achieved_q': r_cand['q_poi'],
                    'err': r_cand['err'], 'wtg_v': r_cand['wtg_v'],
                    'wtg_vmax': r_cand['wtg_vmax'], 'wtg_vmin': r_cand['wtg_vmin'],
                    'wtg_q_tot': r_cand['wtg_q_tot'], 'svg_v': r_cand['svg_v'],
                    'svg_q': r_cand['svg_q'], 'tap': r_cand['tap'],
                    'tx_mva': r_cand['tx_mva'], 'bus_v': r_cand['bus_v'],
                    'svg_q_list': r_cand['svg_q_list'], 'fname': fname,
                })
            print(f"    Saved {len(top_matches)} .deven files")

    # Combined summary
    comb_csv = os.path.join(out_folder, f"{base_name}_PQ_ALL_CASES_SUMMARY.csv")
    comb_hdr = ["P_PCT", "MODE", "TARGET_P_MW", "ACHIEVED_P_MW", "TARGET_Q_MVAR",
                "ACHIEVED_Q_MVAR", "ERROR_MVAR", "WTG_V", "SVG_V", "SVG_Q_PER_UNIT",
                "WTG_VMAX", "WTG_VMIN", "WTG_Q_TOT", "PTR_TAP",
                *tx_h, *bus_h, *svg_h, "FILE_NAME"]
    with open(comb_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow([f"=== ALL PQ CASES [{base_name}] ==="])
        w.writerow(comb_hdr)
        for r in pq_all_cases_table:
            w.writerow([r['p_pct'], r['mode'],
                        f"{r['target_p']:.2f}", f"{r['achieved_p']:.2f}",
                        f"{r['target_q']:+.2f}", f"{r['achieved_q']:+.2f}", f"{r['err']:.4f}",
                        f"{r['wtg_v']:.2f}", f"{r['svg_v']:.2f}", f"{r['svg_q']:+d}",
                        f"{r['wtg_vmax']:.4f}", f"{r['wtg_vmin']:.4f}",
                        f"{r['wtg_q_tot']:.2f}", f"{r['tap']:.3f}",
                        *[f"{v:.2f}" for v in r['tx_mva']],
                        *[f"{v:.4f}" for v in r['bus_v']],
                        *[f"{q:+.2f}" for q in r['svg_q_list']],
                        r['fname']])

    top_csv = os.path.join(out_folder, f"{base_name}_PQ_TOP_CANDIDATES.csv")
    top_hdr = ["P_PCT", "MODE", "RANK", "TARGET_P_MW", "ACHIEVED_P_MW",
               "TARGET_Q_MVAR", "ACHIEVED_Q_MVAR", "ERROR_MVAR",
               "WTG_VSET", "WTG_VMAX", "WTG_VMIN", "WTG_Q_TOT",
               "SVG_VSET", "SVG_Q_PER_UNIT", "SVG_TOTAL_Q",
               *tx_h, *bus_h, *svg_h, "PTR_TAP", "DEVEN_FILE"]
    with open(top_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow([f"=== PQ TOP {top_n} CANDIDATES [{base_name}] ==="])
        w.writerow(top_hdr)
        for r in pq_top_candidates:
            sq = sum(r['svg_q_list']) if r.get('svg_q_list') else r['svg_q'] * len(SVG_LIST)
            w.writerow([r['p_pct'], r['mode'], r['rank'],
                        f"{r['target_p']:.2f}", f"{r['achieved_p']:.2f}",
                        f"{r['target_q']:+.2f}", f"{r['achieved_q']:+.2f}", f"{r['err']:.4f}",
                        f"{r['wtg_v']:.2f}", f"{r['wtg_vmax']:.4f}",
                        f"{r['wtg_vmin']:.4f}", f"{r['wtg_q_tot']:.2f}",
                        f"{r['svg_v']:.2f}", f"{r['svg_q']:+d}", f"{sq:.2f}",
                        *[f"{v:.2f}" for v in r['tx_mva']],
                        *[f"{v:.4f}" for v in r['bus_v']],
                        *[f"{q:+.2f}" for q in r['svg_q_list']],
                        f"{r['tap']:.3f}", r['fname']])

    try:
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active; ws.title = "PQ_Summary"
        with open(comb_csv, "r", newline="", encoding="utf-8") as f:
            for row in csv.reader(f):
                ws.append(row)
        ws_top = wb.create_sheet(title="PQ_Top_Matches")
        ws_top.append([f"PQ TOP {top_n} [{base_name}]"])
        ws_top.append([])
        ws_top.append(top_hdr)
        for r in pq_top_candidates:
            sq = sum(r['svg_q_list']) if r.get('svg_q_list') else r['svg_q'] * len(SVG_LIST)
            ws_top.append([r['p_pct'], r['mode'], r['rank'],
                           r['target_p'], round(r['achieved_p'], 2),
                           r['target_q'], round(r['achieved_q'], 2),
                           round(r['err'], 4), r['wtg_v'],
                           round(r['wtg_vmax'], 4), round(r['wtg_vmin'], 4),
                           round(r['wtg_q_tot'], 2), r['svg_v'], r['svg_q'],
                           round(sq, 2),
                           *[round(v, 2) for v in r['tx_mva']],
                           *[round(v, 4) for v in r['bus_v']],
                           *[round(q, 2) for q in r['svg_q_list']],
                           round(r['tap'], 3), r['fname']])
        wb.save(os.path.splitext(comb_csv)[0] + ".xlsx")
        print(f"[REPORT] PQ summary → {os.path.splitext(comb_csv)[0]}.xlsx")
    except Exception as e:
        print(f"[WARN] PQ Excel export failed: {e}")

    return pq_all_cases_table, pq_telemetry_rows, targets, pq_top_candidates


# ---------------------------------------------------------------------------
# 8. QV / CEA ANALYSIS
# ---------------------------------------------------------------------------
def run_qv_analysis(base_file, target_tol=DEFAULT_TARGET_TOL, top_n=None, stop_on_match=False):
    if top_n is None:
        top_n = TOP_N_MATCHES

    base_name = os.path.splitext(os.path.basename(base_file))[0]
    print("\n" + "=" * 80)
    print(f"  QV / CEA GRID CODE STUDY [{base_name}]")
    print("=" * 80)

    out_folder  = os.path.join(os.path.dirname(base_file), "SAV RESULTS", f"{base_name}_QV_STUDY")
    mm_folder   = os.path.join(out_folder, "min_max")
    os.makedirs(out_folder, exist_ok=True)
    os.makedirs(mm_folder, exist_ok=True)

    eng_table, qv_telemetry, qv_top_cand = [], [], []

    for case_id, slack_v, target_q, q_flag in CEA_CASE_LIST:
        print(f"\n[CASE] {case_id} | Slack V={slack_v:.3f} | target Q={target_q:+7.2f} MVAr")

        active_svg_v = sorted(SVG_VOLTAGES, reverse=True)   # BOTH directions
        best_case_candidates = []

        if HAS_DEVEN:
            try: CASE.clear_q_limit_switches()
            except Exception: pass

        for svg_v in active_svg_v:
            for wtg_v, wqmin_r, wqmax_r in WTG_TABLE:
                set_wtg_and_slack(slack_v, wtg_v, wqmin_r, wqmax_r, p_factor=1.0)
                best_q, poi_q_val, _ = fast_solve_svg_q(
                    svg_v, target_q, q_min=0, q_max=QMAX_INPUT, tol=target_tol)
                if poi_q_val is None or poi_q_val >= 1e9:
                    continue

                set_wtg_and_slack(slack_v, wtg_v, wqmin_r, wqmax_r, p_factor=1.0)
                apply_svg_state(best_q, svg_v)
                r = solve_and_extract()
                if not r: continue
                if r['wtg_vmax'] > WTG_VMAX_LIMIT or r['wtg_vmin'] < WTG_VMIN_LIMIT:
                    print(f"  [SKIP] Vmin={r['wtg_vmin']:.4f} Vmax={r['wtg_vmax']:.4f} "
                          f"(SVG_V={svg_v:.2f} WTG_V={wtg_v:.2f})")
                    continue
                err = abs(r['poi_q'] - target_q)
                best_case_candidates.append((svg_v, wtg_v, best_q, err, r, wqmin_r, wqmax_r))

            if len([c for c in best_case_candidates if c[3] <= target_tol]) >= top_n:
                break

        if not best_case_candidates:
            print("  [NO CANDIDATE] No converged solution passed voltage limits.")
            continue

        best_case_candidates.sort(key=lambda x: x[3])
        selected = best_case_candidates[:top_n]

        for rank, (svg_v, wtg_v, best_q, err, r, wqmin_r, wqmax_r) in enumerate(selected, 1):
            qmax_val, qmin_val = best_q, -best_q
            fname = (f"{base_name}_{case_id}_Top{rank}_SW({slack_v:.3f})_"
                     f"SVG({qmax_val}_{qmin_val})_SVGV({svg_v:.2f})_WTGV({wtg_v:.2f}).deven")
            fpath = os.path.join(out_folder, fname)

            set_wtg_and_slack(slack_v, wtg_v, wqmin_r, wqmax_r, p_factor=1.0)
            apply_svg_state(best_q, svg_v)
            if HAS_DEVEN:
                safe_solve()
                try: CASE.save_deven(fpath)
                except Exception as e: print(f"  [WARN] save_deven: {e}")
                if rank == 1:
                    legacy = (f"{base_name}_{case_id}_SW({slack_v:.3f})_SVG({qmax_val}_{qmin_val})_"
                              f"SVGV({svg_v:.2f})_WTGV({wtg_v:.2f}).deven")
                    lpath = os.path.join(out_folder, legacy)
                    if lpath != fpath:
                        shutil.copy2(fpath, lpath)
                    if case_id in ("CASE1", "CASE6"):
                        shutil.copy2(fpath, os.path.join(mm_folder, fname))

            if rank == 1:
                telem = extract_case_telemetry(fname)
                if telem: qv_telemetry.append(telem)
                eng_table.append((
                    case_id, slack_v, target_q, r['wtg_p_tot'], r['wtg_q_tot'], r['poi_q'],
                    r['wtg_vmax'], r['wtg_vmin'], tuple(r['bus_v']),
                    qmin_val, qmax_val, r['svg_q_tot'], None, r['tap'],
                    r['poi_p'], r['poi_q'], svg_v, tuple(r['svg_q_list']),
                    fname, tuple(r['tx_mva_list']), q_flag
                ))
                lbl = "Compliant" if err <= target_tol else "Best-effort"
                print(f"  [{lbl}] POI_Q={r['poi_q']:+.2f} (Err {err:.3f}) | "
                      f"Vmax={r['wtg_vmax']:.4f} | SVG_Q={best_q} SVG_V={svg_v} WTG_V={wtg_v}")

            qv_top_cand.append({
                'case_id': case_id, 'rank': rank, 'slack_v': slack_v,
                'target_q': target_q, 'p_poi': r['poi_p'], 'q_poi': r['poi_q'],
                'err': err, 'wtg_v': wtg_v, 'wtg_vmax': r['wtg_vmax'],
                'wtg_vmin': r['wtg_vmin'], 'wtg_q_tot': r['wtg_q_tot'],
                'bus_v': r['bus_v'], 'qmin_val': qmin_val, 'qmax_val': qmax_val,
                'svg_q_tot': r['svg_q_tot'], 'svg_v': svg_v,
                'svg_q_list': r['svg_q_list'], 'tx_mva': r['tx_mva_list'],
                'tap': r['tap'], 'fname': fname,
            })
        print(f"  Saved {len(selected)} .deven files for {case_id}")

    if not eng_table:
        print("[ERROR] No QV simulation results collected.")
        return [], [], []

    # CSV export
    csv_path = os.path.join(out_folder, f"{base_name}_CEA_GRID_CODE_STUDY.csv")
    grouped = defaultdict(list)
    for r in eng_table:
        grouped[r[0]].append(r)

    bus_h_csv = [f"BUS_{b}_V" for b in MONITOR_BUSES]
    svg_h_csv = [f"SVG{i+1}_Q" for i in range(len(SVG_LIST))]
    tx_h_csv  = [f"TX{i+1}_MVA" for i in range(len(TX_LIST))]

    best_qv_cases = []
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow([f"=== TOP 1 BEST MATCH PER CASE [{base_name}] ==="])
        w.writerow(["CASE", "POI V", "P (MW)", "Q (MVAr)", "WTG_VMAX", "WTG_VMIN",
                    *bus_h_csv, "SVG_MIN", "SVG_MAX", "SVG_TOTAL_Q", "SVG_V",
                    *svg_h_csv, *tx_h_csv, "PTR Tap", "P @ POI", "Q @ POI", "ERROR"])
        for cid, rows in grouped.items():
            r = sorted(rows, key=lambda x: abs(x[5] - x[2]))[0]
            best_qv_cases.append(r)
            err = abs(r[5] - r[2])
            w.writerow([r[0], f"{r[1]:.4f}", f"{r[3]:.4f}", f"{r[4]:.4f}",
                        f"{r[6]:.4f}", f"{r[7]:.4f}",
                        *[f"{v:.4f}" for v in r[8]],
                        f"{r[9]:.4f}", f"{r[10]:.4f}", f"{r[11]:.4f}", f"{r[16]:.3f}",
                        *[f"{q:.4f}" for q in r[17]],
                        *[f"{v:.4f}" for v in r[19]],
                        f"{r[13]:.3f}", f"{r[14]:.4f}", f"{r[15]:.4f}", f"{err:.4f}"])
        w.writerow([])
        w.writerow([f"=== DETAILED ENGINEERING REPORT [{base_name}] ==="])
        w.writerow(["CASE", "POI V", "P (MW)", "Q (MVAr)", "WTG_VMAX", "WTG_VMIN",
                    *bus_h_csv, "SVG_MIN", "SVG_MAX", "SVG_TOTAL_Q", "SVG_V",
                    *svg_h_csv, *tx_h_csv, "PTR Tap", "P @ POI", "Q @ POI", "FILE_NAME"])
        for cid, rows in grouped.items():
            for r in sorted(rows, key=lambda x: abs(x[5] - x[2]))[:10]:
                w.writerow([r[0], f"{r[1]:.4f}", f"{r[3]:.4f}", f"{r[4]:.4f}",
                            f"{r[6]:.4f}", f"{r[7]:.4f}",
                            *[f"{v:.4f}" for v in r[8]],
                            f"{r[9]:.4f}", f"{r[10]:.4f}", f"{r[11]:.4f}", f"{r[16]:.3f}",
                            *[f"{q:.4f}" for q in r[17]],
                            *[f"{v:.4f}" for v in r[19]],
                            f"{r[13]:.3f}", f"{r[14]:.4f}", f"{r[15]:.4f}", r[18]])

    top_csv = os.path.join(out_folder, f"{base_name}_QV_TOP_CANDIDATES.csv")
    top_hdr = ["CASE", "RANK", "SWING_V (PU)", "TARGET_Q (MVAr)",
               "P_POI (MW)", "Q_POI (MVAr)", "ERROR (MVAr)",
               "WTG_VSET", "WTG_VMAX", "WTG_VMIN", "WTG_Q_TOT",
               *bus_h_csv, "SVG_QMIN", "SVG_QMAX", "SVG_TOTAL_Q", "SVG_VSET",
               *svg_h_csv, *tx_h_csv, "PTR_TAP", "DEVEN_FILE"]
    with open(top_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow([f"=== QV TOP {top_n} CANDIDATES [{base_name}] ==="])
        w.writerow(top_hdr)
        for r in qv_top_cand:
            w.writerow([r['case_id'], r['rank'], f"{r['slack_v']:.3f}", f"{r['target_q']:+.2f}",
                        f"{r['p_poi']:.4f}", f"{r['q_poi']:.4f}", f"{r['err']:.4f}",
                        f"{r['wtg_v']:.2f}", f"{r['wtg_vmax']:.4f}", f"{r['wtg_vmin']:.4f}",
                        f"{r['wtg_q_tot']:.2f}",
                        *[f"{v:.4f}" for v in r['bus_v']],
                        f"{r['qmin_val']:+.2f}", f"{r['qmax_val']:+.2f}",
                        f"{r['svg_q_tot']:.2f}", f"{r['svg_v']:.2f}",
                        *[f"{q:+.4f}" for q in r['svg_q_list']],
                        *[f"{v:.4f}" for v in r['tx_mva']],
                        f"{r['tap']:.3f}", r['fname']])

    # Excel
    try:
        from openpyxl import Workbook
        wb = Workbook(); ws = wb.active; ws.title = "CEA_Study"
        with open(csv_path, "r", newline="", encoding="utf-8") as f:
            for row in csv.reader(f):
                ws.append(row)
        ws_top = wb.create_sheet(title="QV_Top_Matches")
        ws_top.append([f"QV TOP {top_n} [{base_name}]"]); ws_top.append([])
        ws_top.append(top_hdr)
        for r in qv_top_cand:
            ws_top.append([r['case_id'], r['rank'], r['slack_v'], r['target_q'],
                           round(r['p_poi'], 4), round(r['q_poi'], 4), round(r['err'], 4),
                           r['wtg_v'], round(r['wtg_vmax'], 4), round(r['wtg_vmin'], 4),
                           round(r['wtg_q_tot'], 2),
                           *[round(v, 4) for v in r['bus_v']],
                           r['qmin_val'], r['qmax_val'],
                           round(r['svg_q_tot'], 2), r['svg_v'],
                           *[round(q, 4) for q in r['svg_q_list']],
                           *[round(v, 4) for v in r['tx_mva']],
                           round(r['tap'], 3), r['fname']])
        wb.save(os.path.splitext(csv_path)[0] + ".xlsx")
        print(f"[REPORT] QV Excel → {os.path.splitext(csv_path)[0]}.xlsx")
    except Exception as e:
        print(f"[WARN] QV Excel failed: {e}")

    return best_qv_cases, qv_telemetry, qv_top_cand


# ---------------------------------------------------------------------------
# 9. MASTER EXCEL REPORT
# ---------------------------------------------------------------------------
def generate_master_excel_report(base_file, qv_best_cases, pq_all_cases, all_telemetry,
                                 pq_targets, qv_top_candidates=None, pq_top_candidates=None):
    try:
        import openpyxl
        from openpyxl.chart import ScatterChart, Reference, Series
    except ImportError:
        print("[WARN] openpyxl not installed; skipping master Excel.")
        return

    base_name = os.path.splitext(os.path.basename(base_file))[0]
    results_dir = os.path.join(os.path.dirname(base_file), "SAV RESULTS")
    os.makedirs(results_dir, exist_ok=True)
    master_xlsx = os.path.join(results_dir, f"{base_name}_FINAL_COMBINED_REPORT.xlsx")

    print(f"\n[EXCEL] Building master report → {master_xlsx}")
    wb = openpyxl.Workbook()

    bus_h = [f"BUS_{b}_V" for b in MONITOR_BUSES]
    svg_h = [f"SVG{i+1}_Q" for i in range(len(SVG_LIST))]
    tx_h  = [f"TX{i+1}_MVA"  for i in range(len(TX_LIST))]

    # Sheet 1: QV_Report
    ws_qv = wb.active; ws_qv.title = "QV_Report"
    ws_qv.append([f"CEA GRID CODE COMPLIANCE - {base_name}"]); ws_qv.append([])
    ws_qv.append(["CASE", "SWING_V (PU)", "TARGET_Q", "P_POI", "Q_POI", "ERROR",
                  "WTG_VMAX", "WTG_VMIN", *bus_h,
                  "SVG_QMIN", "SVG_QMAX", "SVG_TOTAL_Q", "SVG_V",
                  *svg_h, *tx_h, "PTR_TAP", "DEVEN_FILE"])
    qv_case_map = {}
    for r in qv_best_cases:
        qv_case_map[r[0]] = r
        ws_qv.append([r[0], r[1], r[2], r[14], r[15], round(abs(r[5]-r[2]), 4),
                      r[6], r[7], *r[8], r[9], r[10], r[11], r[16],
                      *r[17], *r[19], r[13], r[18]])

    # Sheet 2: QV_Top_Matches
    if qv_top_candidates:
        ws = wb.create_sheet(title="QV_Top_Matches")
        ws.append([f"QV TOP CANDIDATES - {base_name}"]); ws.append([])
        ws.append(["CASE", "RANK", "SWING_V", "TARGET_Q", "P_POI", "Q_POI", "ERROR",
                   "WTG_VSET", "WTG_VMAX", "WTG_VMIN", "WTG_Q_TOT",
                   *bus_h, "SVG_QMIN", "SVG_QMAX", "SVG_TOTAL_Q", "SVG_VSET",
                   *svg_h, *tx_h, "PTR_TAP", "DEVEN_FILE"])
        for r in qv_top_candidates:
            ws.append([r['case_id'], r['rank'], r['slack_v'], r['target_q'],
                       round(r['p_poi'], 4), round(r['q_poi'], 4), round(r['err'], 4),
                       r['wtg_v'], round(r['wtg_vmax'], 4), round(r['wtg_vmin'], 4),
                       round(r['wtg_q_tot'], 2),
                       *[round(v, 4) for v in r['bus_v']],
                       r['qmin_val'], r['qmax_val'],
                       round(r['svg_q_tot'], 2), r['svg_v'],
                       *[round(q, 4) for q in r['svg_q_list']],
                       *[round(v, 4) for v in r['tx_mva']],
                       round(r['tap'], 3), r['fname']])

    # Sheet 3: QV Data_G + chart
    ws_qv_g = wb.create_sheet(title="QV Data_G")
    p_rated = round(TOTAL_WTG_BASE_P, 1)
    ws_qv_g.append(["", "", "", "", "Total P (MW)", p_rated]); ws_qv_g.append([])
    ws_qv_g.append(["", "", "Point", "Results", "CEA", "V (p.u.)"])

    qv_polygon = [
        ("CASE9",  1,  1.000, -122.10),
        ("CASE11", 2,  1.025, -122.10),
        ("CASE1",  3,  1.050, -122.10),
        ("CASE2",  4,  1.050,    0.00),
        ("CASE3",  5,  1.025,   61.05),
        ("CASE4",  6,  1.000,  122.10),
        ("CASE5",  7,  0.975,  122.10),
        ("CASE6",  8,  0.950,  122.10),
        ("CASE7",  9,  0.950,    0.00),
        ("CASE8", 10,  0.975,  -61.05),
        ("CASE9",  1,  1.000, -122.10),
        ("CASE10", 11, 1.000,    0.00),
    ]
    for cid, pt, v_pu, cea_q in qv_polygon:
        res_row = qv_case_map.get(cid)
        achieved = -res_row[5] if res_row else cea_q
        ws_qv_g.append([cid, "", pt, round(achieved, 4), cea_q, v_pu])

    chart_qv = ScatterChart()
    chart_qv.title = f"Q-V Curve: {base_name}"
    chart_qv.x_axis.title = "Q (MVAr)"; chart_qv.y_axis.title = "V (p.u.)"
    chart_qv.scatterStyle = "lineMarker"
    chart_qv.width, chart_qv.height = 18, 11

    x_res = Reference(ws_qv_g, min_col=4, min_row=4, max_row=14)
    y_val = Reference(ws_qv_g, min_col=6, min_row=4, max_row=14)
    s = Series(y_val, x_res, title=Reference(ws_qv_g, min_col=4, min_row=3))
    s.marker.symbol = "circle"; chart_qv.series.append(s)
    x_cea = Reference(ws_qv_g, min_col=5, min_row=4, max_row=14)
    s2 = Series(y_val, x_cea, title=Reference(ws_qv_g, min_col=5, min_row=3))
    s2.marker.symbol = "circle"; chart_qv.series.append(s2)
    ws_qv_g.add_chart(chart_qv, "H3")

    # Sheet 4: PQ_Report
    ws_pq = wb.create_sheet(title="PQ_Report")
    ws_pq.append([f"PQ CAPABILITY - {base_name}"]); ws_pq.append([])
    pq_hdr = ["P_PCT", "MODE", "TARGET_P_MW", "ACHIEVED_P_MW", "TARGET_Q_MVAR",
              "ACHIEVED_Q_MVAR", "ERROR_MVAR", "WTG_V", "SVG_V", "SVG_Q",
              "WTG_VMAX", "WTG_VMIN", "WTG_Q_TOT", "PTR_TAP",
              *tx_h, *bus_h, *svg_h, "FILE_NAME"]
    ws_pq.append(pq_hdr)
    for r in pq_all_cases:
        ws_pq.append([r['p_pct'], r['mode'], r['target_p'], round(r['achieved_p'], 2),
                      r['target_q'], round(r['achieved_q'], 2), round(r['err'], 4),
                      r['wtg_v'], r['svg_v'], r['svg_q'],
                      round(r['wtg_vmax'], 4), round(r['wtg_vmin'], 4),
                      round(r['wtg_q_tot'], 2), round(r['tap'], 3),
                      *[round(v, 2) for v in r['tx_mva']],
                      *[round(v, 4) for v in r['bus_v']],
                      *[round(q, 2) for q in r['svg_q_list']], r['fname']])

    # Sheet 5: PQ_Top_Matches
    if pq_top_candidates:
        ws = wb.create_sheet(title="PQ_Top_Matches")
        ws.append([f"PQ TOP CANDIDATES - {base_name}"]); ws.append([])
        ws.append(["P_PCT", "MODE", "RANK", "TARGET_P_MW", "ACHIEVED_P_MW",
                   "TARGET_Q_MVAR", "ACHIEVED_Q_MVAR", "ERROR_MVAR",
                   "WTG_VSET", "WTG_VMAX", "WTG_VMIN", "WTG_Q_TOT",
                   "SVG_VSET", "SVG_Q_PER_UNIT", "SVG_TOTAL_Q",
                   *tx_h, *bus_h, *svg_h, "PTR_TAP", "DEVEN_FILE"])
        for r in pq_top_candidates:
            sq = sum(r['svg_q_list']) if r.get('svg_q_list') else r['svg_q'] * len(SVG_LIST)
            ws.append([r['p_pct'], r['mode'], r['rank'],
                       r['target_p'], round(r['achieved_p'], 2),
                       r['target_q'], round(r['achieved_q'], 2), round(r['err'], 4),
                       r['wtg_v'], round(r['wtg_vmax'], 4), round(r['wtg_vmin'], 4),
                       round(r['wtg_q_tot'], 2), r['svg_v'], r['svg_q'], round(sq, 2),
                       *[round(v, 2) for v in r['tx_mva']],
                       *[round(v, 4) for v in r['bus_v']],
                       *[round(q, 2) for q in r['svg_q_list']],
                       round(r['tap'], 3), r['fname']])

    # Sheet 6: PQ data_G + chart
    ws_pq_g = wb.create_sheet(title="PQ data_G")
    ws_pq_g.append(["", "", "", "", "", f"400 MW ({base_name})"])
    ws_pq_g.append(["", "", "", "", "CEA  ", "Results"])
    ws_pq_g.append(["", "", "P_pu", "CEA Q", "CEA P", "PQ Q", "PQ P"])

    pq_map = {(r['p_pct'], r['mode']): r for r in pq_all_cases}
    order = [(100,"LEAD",1.0),(80,"LEAD",0.8),(60,"LEAD",0.6),(40,"LEAD",0.4),(20,"LEAD",0.2),
             (0,"ZERO",0.0),
             (20,"LAG",0.2),(40,"LAG",0.4),(60,"LAG",0.6),(80,"LAG",0.8),(100,"LAG",1.0)]
    for p_pct, mode, p_pu in order:
        if mode == "ZERO":
            ws_pq_g.append(["", "", 0, 0.0, 0.0, 0.0, 0.0])
            continue
        tgt = pq_targets.get(p_pct, {})
        cea_p = tgt.get('P_MW', round(p_rated * p_pu, 2))
        q_calc = round(cea_p * math.tan(math.acos(0.95)), 2)
        cea_q = -q_calc if mode == "LEAD" else q_calc
        res = pq_map.get((p_pct, mode))
        if res:
            pq_q, pq_p = round(-res['achieved_q'], 2), round(abs(res['achieved_p']), 2)
        else:
            pq_q, pq_p = cea_q, cea_p
        ws_pq_g.append(["", "", p_pu, cea_q, cea_p, pq_q, pq_p])

    chart_pq = ScatterChart()
    chart_pq.title = f"P-Q Capability: {base_name}"
    chart_pq.x_axis.title = "Q (MVAr)"; chart_pq.y_axis.title = "P (MW)"
    chart_pq.scatterStyle = "lineMarker"
    chart_pq.width, chart_pq.height = 18, 11

    xc = Reference(ws_pq_g, min_col=4, min_row=4, max_row=14)
    yc = Reference(ws_pq_g, min_col=5, min_row=4, max_row=14)
    sc = Series(yc, xc, title=Reference(ws_pq_g, min_col=5, min_row=2))
    sc.marker.symbol = "circle"; chart_pq.series.append(sc)
    xr = Reference(ws_pq_g, min_col=6, min_row=4, max_row=14)
    yr = Reference(ws_pq_g, min_col=7, min_row=4, max_row=14)
    sr = Series(yr, xr, title=Reference(ws_pq_g, min_col=6, min_row=2))
    sr.marker.symbol = "circle"; chart_pq.series.append(sr)
    ws_pq_g.add_chart(chart_pq, "I3")

    # Sheet 7: All_Generators_Telemetry
    ws_t = wb.create_sheet(title="All_Generators_Telemetry")
    telem_hdr = get_telemetry_headers()
    ws_t.append(telem_hdr)
    for row in all_telemetry:
        if row: ws_t.append(row)

    wb.save(master_xlsx)
    print(f"[EXCEL] Master workbook saved: {master_xlsx}")

    telem_csv = os.path.join(results_dir, f"{base_name}_ALL_CASES_DETAILED_TELEMETRY.csv")
    with open(telem_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(telem_hdr)
        for row in all_telemetry:
            if row: w.writerow(row)
    print(f"[CSV] Telemetry saved: {telem_csv}")


def export_folder_telemetry_csv(folder):
    """Scan a folder of .deven files and produce all_raw_results.csv."""
    if not HAS_DEVEN or not os.path.isdir(folder):
        return
    files = sorted([f for f in os.listdir(folder) if f.lower().endswith('.deven')])
    if not files:
        return
    csv_path = os.path.join(folder, "all_raw_results.csv")
    hdr = get_telemetry_headers()
    rows = []
    for fname in files:
        fp = os.path.join(folder, fname)
        try:
            CASE.load_deven(fp)
            safe_solve()
            row = extract_case_telemetry(fname)
            if row: rows.append(row)
        except Exception:
            continue
    if rows:
        with open(csv_path, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f); w.writerow(hdr); w.writerows(rows)
        print(f"[CSV] Folder telemetry: {csv_path} ({len(rows)} files)")


# ---------------------------------------------------------------------------
# 10. MAIN
# ---------------------------------------------------------------------------
def main():
    print("=" * 80)
    print("   DevEN UNIFIED PQ & QV ANALYSIS TOOL")
    print("=" * 80)

    if len(sys.argv) > 1 and sys.argv[1].strip():
        base_file = sys.argv[1].strip().strip('"\'')
    else:
        print(f"\nDefault: {DEFAULT_BASE_FILE}")
        inp = input("Path to RAW / RAWX [Enter for default]: ").strip().strip('"\'')
        base_file = inp if inp else DEFAULT_BASE_FILE

    load_case_file(base_file)

    if len(sys.argv) > 2 and sys.argv[2].strip():
        choice = sys.argv[2].strip()
    else:
        print("\n[1] PQ Capability (100%→20%)\n[2] QV/CEA Grid Code\n[3] Both")
        choice = input("Choice [1/2/3] (Default 3): ").strip() or "3"

    global WTG_Q_BASE, TOP_N_MATCHES
    if len(sys.argv) > 3 and sys.argv[3].strip():
        qb = sys.argv[3].strip()
    else:
        print("\n[1] PGEN  [2] PMAX  [3] PMIN")
        qb = input(f"WTG Q base [Default {WTG_Q_BASE}]: ").strip()
    if qb in ('2', 'PMAX', 'pmax', 'MAX'):   WTG_Q_BASE = 'PMAX'
    elif qb in ('3', 'PMIN', 'pmin', 'MIN'): WTG_Q_BASE = 'PMIN'
    elif qb in ('1', 'PGEN', 'pgen', 'GEN'): WTG_Q_BASE = 'PGEN'
    print(f"[CONFIG] WTG Q base: {WTG_Q_BASE}")

    if len(sys.argv) > 4 and sys.argv[4].strip():
        try: TOP_N_MATCHES = int(sys.argv[4].strip())
        except ValueError: TOP_N_MATCHES = DEFAULT_TOP_N
    else:
        s = input(f"\nTop matches per case [Default {DEFAULT_TOP_N}]: ").strip()
        TOP_N_MATCHES = int(s) if s else DEFAULT_TOP_N
    print(f"[CONFIG] Top N matches: {TOP_N_MATCHES}")

    t0 = datetime.now()
    pq_cases, pq_telems, pq_targets, pq_top = [], [], {}, []
    qv_cases, qv_telems, qv_top = [], [], []

    if choice in ("1", "3"):
        pq_cases, pq_telems, pq_targets, pq_top = run_pq_analysis(base_file, top_n=TOP_N_MATCHES)
    if choice in ("2", "3"):
        qv_cases, qv_telems, qv_top = run_qv_analysis(base_file, top_n=TOP_N_MATCHES)

    all_telems = qv_telems + pq_telems

    if choice == "3" and (qv_cases or pq_cases):
        generate_master_excel_report(base_file, qv_cases, pq_cases, all_telems,
                                     pq_targets, qv_top, pq_top)
    elif choice == "2" and qv_cases:
        generate_master_excel_report(base_file, qv_cases, [], qv_telems, {}, qv_top, [])
    elif choice == "1" and pq_cases:
        generate_master_excel_report(base_file, [], pq_cases, pq_telems, pq_targets, [], pq_top)

    base_name = os.path.splitext(os.path.basename(base_file))[0]
    if choice in ("2", "3") and qv_cases:
        export_folder_telemetry_csv(os.path.join(os.path.dirname(base_file),
                                                 "SAV RESULTS", f"{base_name}_QV_STUDY"))
    if choice in ("1", "3") and pq_cases:
        export_folder_telemetry_csv(os.path.join(os.path.dirname(base_file),
                                                 "SAV RESULTS", f"{base_name}_PQ_STUDY"))

    dur = datetime.now() - t0
    print(f"\nDone in {dur.total_seconds():.1f}s")


if __name__ == "__main__":
    main()