import pandas as pd
import numpy as np
from collections import defaultdict
import time
import copy
import itertools
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side)
from openpyxl.utils import get_column_letter

# ════════════════════════════════════════════════════════════════
#  PARAMETER GRID
# ════════════════════════════════════════════════════════════════
PARAM_GRID = {
    "min_gap":         [3, 4],
    "lookahead_depth": [6, 8, 12],
    "max_attempts":    [20],
}

INPUT_FILE        = "mock_schedule.xlsx"
OUTPUT_SCHEDULE   = "Final_Optimal_Schedule.xlsx"
OUTPUT_SUMMARY    = "Candidate_Summary.xlsx"
OUTPUT_GRID_LOG   = "Grid_Search_Results.xlsx"

# Candidates with FEWER than this many total interviews across all companies
# will use FEW_INTERVIEWS_GAP instead of min_gap.
# Candidates with >= this many interviews use the configured min_gap.
FEW_INTERVIEWS_THRESHOLD = 10
FEW_INTERVIEWS_GAP       = 3


# ════════════════════════════════════════════════════════════════
#  SAFE SAVE
# ════════════════════════════════════════════════════════════════
def safe_save_df(df: pd.DataFrame, preferred_path: str) -> str:
    for suffix in ["", f"_{int(time.time())}", "_v2", "_v3"]:
        path = preferred_path if suffix == "" else preferred_path.replace(".xlsx", f"{suffix}.xlsx")
        try:
            df.to_excel(path, index=False)
            return path
        except PermissionError:
            print(f"  ⚠️  '{path}' is locked — trying another name...")
    raise IOError("Cannot save file. Close all Excel windows and retry.")


def safe_save_wb(wb: Workbook, preferred_path: str) -> str:
    for suffix in ["", f"_{int(time.time())}", "_v2", "_v3"]:
        path = preferred_path if suffix == "" else preferred_path.replace(".xlsx", f"{suffix}.xlsx")
        try:
            wb.save(path)
            return path
        except PermissionError:
            print(f"  ⚠️  '{path}' is locked — trying another name...")
    raise IOError("Cannot save file. Close all Excel windows and retry.")


# ════════════════════════════════════════════════════════════════
#  VALIDATOR
# ════════════════════════════════════════════════════════════════
def effective_gap(candidate: str, cand_total_count: dict, min_gap: int) -> int:
    """
    Candidates with < FEW_INTERVIEWS_THRESHOLD total interviews get gap=1
    (consecutive slots allowed). Others use the configured min_gap.
    """
    return FEW_INTERVIEWS_GAP if cand_total_count.get(candidate, 0) < FEW_INTERVIEWS_THRESHOLD else min_gap


def validate_schedule(final_schedule, all_candidates, min_gap, total_columns, cand_total_count):
    violations = 0
    feedback_boosts = defaultdict(int)

    max_len = max((len(v) for v in final_schedule.values()), default=0)
    if max_len == 0:
        return 999, feedback_boosts

    grid = {col: list(v) + [''] * (max_len - len(v)) for col, v in final_schedule.items()}

    cands_in_first_4 = set()
    cand_counts_16   = defaultdict(int)
    morning_blanks   = 0

    for row in range(max_len):
        for col in grid:
            cand = grid[col][row]
            if cand:
                if row < 4:  cands_in_first_4.add(cand)
                if row < 16: cand_counts_16[cand] += 1
            elif row < 12:
                morning_blanks += 1

    for cand in all_candidates:
        if cand not in cands_in_first_4:
            violations += 1
            feedback_boosts[cand] += 10000

    for cand in all_candidates:
        if cand_counts_16[cand] < 3:
            missed = 3 - cand_counts_16[cand]
            violations += missed
            feedback_boosts[cand] += 5000 * missed

    # Per-candidate gap check — uses individual effective gap threshold
    for col, slots in grid.items():
        last_seen = {}
        for row, cand in enumerate(slots):
            if cand:
                eff = effective_gap(cand, cand_total_count, min_gap)
                if cand in last_seen and (row - last_seen[cand]) < eff:
                    violations += 1
                    feedback_boosts[cand] += 3000
                last_seen[cand] = row

    allowed_blanks = total_columns * 1.5
    if morning_blanks > allowed_blanks:
        violations += int(morning_blanks * 2)

    return violations, feedback_boosts


# ════════════════════════════════════════════════════════════════
#  CORE SCHEDULER
# ════════════════════════════════════════════════════════════════
def run_scheduler(original_company_queues, all_candidates, cols,
                  min_gap, lookahead_depth, max_attempts, cand_total_count):

    total_columns  = len(cols)
    total_slots    = sum(len(q) for q in original_company_queues.values())
    best_schedule  = None
    best_violations = float('inf')
    dynamic_boosts  = defaultdict(int)

    for attempt in range(1, max_attempts + 1):
        company_queues   = copy.deepcopy(original_company_queues)
        cand_stats       = {c: {'count': 0, 'last_row': -999} for c in all_candidates}
        current_schedule = {col: [] for col in cols}
        current_row      = 0

        while any(len(q) > 0 for q in company_queues.values()):
            if current_row > total_slots:
                break

            assigned_this_row = set()

            for company in cols:
                queue = company_queues[company]
                if not queue:
                    current_schedule[company].append('')
                    continue

                best_candidate = None
                best_score     = -float('inf')
                best_idx       = -1

                for i in range(min(lookahead_depth, len(queue))):
                    candidate = queue[i]
                    if candidate in assigned_this_row:
                        continue
                    eff = effective_gap(candidate, cand_total_count, min_gap)
                    if current_row - cand_stats[candidate]['last_row'] < eff:
                        continue

                    c_count = cand_stats[candidate]['count']
                    score   = dynamic_boosts[candidate] + 8000

                    if current_row < 12:
                        score += 3000

                    if current_row < 4:
                        score += 10000 if c_count == 0 else -8000
                    elif current_row < 16:
                        if c_count < 3:    score += 2000 * (3 - c_count)
                        elif c_count >= 4: score -= 8000

                    score -= i * 300

                    rows_since = current_row - cand_stats[candidate]['last_row']
                    if rows_since > 0 and cand_stats[candidate]['last_row'] != -999:
                        score += rows_since * 50

                    if score > best_score:
                        best_score, best_candidate, best_idx = score, candidate, i

                if best_candidate is not None and best_score > -5000:
                    current_schedule[company].append(best_candidate)
                    assigned_this_row.add(best_candidate)
                    cand_stats[best_candidate]['last_row'] = current_row
                    cand_stats[best_candidate]['count']   += 1
                    company_queues[company].pop(best_idx)
                else:
                    current_schedule[company].append('')

            current_row += 1   # ← once per full row

        violations, new_boosts = validate_schedule(
            current_schedule, all_candidates, min_gap, total_columns, cand_total_count
        )

        if violations < best_violations:
            best_violations = violations
            best_schedule   = copy.deepcopy(current_schedule)

        if violations == 0:
            break

        for cand, val in new_boosts.items():
            dynamic_boosts[cand] += val

    return best_schedule, best_violations


# ════════════════════════════════════════════════════════════════
#  CANDIDATE SUMMARY EXCEL GENERATOR
# ════════════════════════════════════════════════════════════════
def build_candidate_summary(best_schedule: dict, min_gap: int, cand_total_count: dict) -> Workbook:
    """
    Sheet 1 — Per-Candidate Detail
      Candidate | Interview # | Company | Slot (Row) | Session | Gap from Prev
    Sheet 2 — Candidate Overview
      Candidate | Total Interviews | First Slot | Last Slot | Morning Count | Afternoon Count | Status
    """

    # ── helpers ──────────────────────────────────────────────────
    def thin_border():
        s = Side(style='thin', color='CCCCCC')
        return Border(left=s, right=s, top=s, bottom=s)

    def header_fill(hex_color):
        return PatternFill('solid', start_color=hex_color, end_color=hex_color)

    def cell_fill(hex_color):
        return PatternFill('solid', start_color=hex_color, end_color=hex_color)

    HEADER_BLUE   = '1F4E79'
    HEADER_GREEN  = '1A5276'
    ALT_ROW       = 'EBF5FB'
    WHITE         = 'FFFFFF'
    OK_GREEN      = 'D5F5E3'
    WARN_YELLOW   = 'FEF9E7'
    BAD_RED       = 'FADBD8'

    # ── build raw data ────────────────────────────────────────────
    max_len    = max(len(v) for v in best_schedule.values())
    cols       = list(best_schedule.keys())
    grid       = {c: list(v) + [''] * (max_len - len(v)) for c, v in best_schedule.items()}

    # candidate → list of (slot_number, company)
    cand_appearances = defaultdict(list)
    for row in range(max_len):
        for col in cols:
            cand = grid[col][row]
            if cand:
                cand_appearances[cand].append((row + 1, col))   # 1-indexed slot

    def session_label(row_1idx):
        """Label slot as Morning / Afternoon / Evening."""
        r = row_1idx - 1   # 0-indexed
        if r < 8:   return 'Morning'
        if r < 16:  return 'Afternoon'
        return 'Evening'

    # ── SHEET 1: Per-Candidate Detail ────────────────────────────
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Interview Details"

    # freeze panes & zoom
    ws1.freeze_panes = 'A2'
    ws1.sheet_view.zoomScale = 95

    detail_headers = [
        "Candidate", "Interview #", "Company",
        "Slot (Row)", "Session", "Gap from Prev Slot", "Gap Rule"
    ]
    col_widths_d = [22, 14, 28, 14, 14, 20, 14]

    for ci, (h, w) in enumerate(zip(detail_headers, col_widths_d), 1):
        cell = ws1.cell(row=1, column=ci, value=h)
        cell.font      = Font(bold=True, color='FFFFFF', name='Arial', size=11)
        cell.fill      = header_fill(HEADER_BLUE)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border    = thin_border()
        ws1.column_dimensions[get_column_letter(ci)].width = w

    ws1.row_dimensions[1].height = 30

    data_row = 2
    for cand in sorted(cand_appearances.keys()):
        appearances = sorted(cand_appearances[cand], key=lambda x: x[0])
        for int_num, (slot, company) in enumerate(appearances, 1):
            prev_slot = appearances[int_num - 2][0] if int_num > 1 else None
            gap       = (slot - prev_slot) if prev_slot else '—'
            eff       = effective_gap(cand, cand_total_count, min_gap)
            gap_rule  = f'≥ {eff} (tight)' if eff == FEW_INTERVIEWS_GAP else f'≥ {eff} (normal)'

            row_vals  = [cand, int_num, company, slot, session_label(slot), gap, gap_rule]
            fill_color = ALT_ROW if (data_row % 2 == 0) else WHITE

            gap_ok = True
            if isinstance(gap, int) and gap < eff:
                gap_ok = False

            for ci, val in enumerate(row_vals, 1):
                cell = ws1.cell(row=data_row, column=ci, value=val)
                cell.font      = Font(name='Arial', size=10)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border    = thin_border()
                if ci == 6 and not gap_ok:
                    cell.fill = cell_fill('FADBD8')
                    cell.font = Font(name='Arial', size=10, bold=True, color='C0392B')
                elif ci == 7:
                    # colour the rule cell based on tight vs normal
                    cell.fill = cell_fill('FEF9E7') if eff == FEW_INTERVIEWS_GAP else cell_fill('D5F5E3')
                    cell.font = Font(name='Arial', size=9, italic=True)
                else:
                    cell.fill = cell_fill(fill_color)

            data_row += 1

    # ── SHEET 2: Candidate Overview ──────────────────────────────
    ws2 = wb.create_sheet("Candidate Overview")
    ws2.freeze_panes = 'A2'
    ws2.sheet_view.zoomScale = 95

    overview_headers = [
        "Candidate", "Total Interviews", "Gap Rule",
        "First Slot", "Last Slot",
        "Morning", "Afternoon", "Evening",
        "In First 4 Slots?", "≥3 by Row 16?", "Status"
    ]
    col_widths_o = [22, 18, 16, 12, 12, 12, 14, 12, 18, 18, 14]

    for ci, (h, w) in enumerate(zip(overview_headers, col_widths_o), 1):
        cell = ws2.cell(row=1, column=ci, value=h)
        cell.font      = Font(bold=True, color='FFFFFF', name='Arial', size=11)
        cell.fill      = header_fill(HEADER_GREEN)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border    = thin_border()
        ws2.column_dimensions[get_column_letter(ci)].width = w

    ws2.row_dimensions[1].height = 35

    for r_idx, cand in enumerate(sorted(cand_appearances.keys()), 2):
        appearances = sorted(cand_appearances[cand], key=lambda x: x[0])
        slots       = [a[0] for a in appearances]

        total   = len(slots)
        first_s = min(slots)
        last_s  = max(slots)
        morning = sum(1 for s in slots if session_label(s) == 'Morning')
        afternn = sum(1 for s in slots if session_label(s) == 'Afternoon')
        evening = sum(1 for s in slots if session_label(s) == 'Evening')

        eff      = effective_gap(cand, cand_total_count, min_gap)
        gap_rule = f'≥ {eff}  (tight)' if eff == FEW_INTERVIEWS_GAP else f'≥ {eff}  (normal)'

        in_first4  = '✅' if first_s <= 4 else '❌'
        ge3_by16   = '✅' if sum(1 for s in slots if s <= 16) >= 3 else '❌'

        gap_violation = any(
            (slots[i] - slots[i-1]) < eff for i in range(1, len(slots))
        )
        if in_first4 == '✅' and ge3_by16 == '✅' and not gap_violation:
            status, s_color = '✅ OK', OK_GREEN
        elif gap_violation:
            status, s_color = '⚠️ Gap Issue', WARN_YELLOW
        else:
            status, s_color = '❌ Needs Fix', BAD_RED

        row_vals   = [cand, total, gap_rule, first_s, last_s, morning, afternn, evening,
                      in_first4, ge3_by16, status]
        fill_color = ALT_ROW if (r_idx % 2 == 0) else WHITE

        for ci, val in enumerate(row_vals, 1):
            cell = ws2.cell(row=r_idx, column=ci, value=val)
            cell.font      = Font(name='Arial', size=10)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border    = thin_border()
            if ci == 11:
                cell.fill = cell_fill(s_color)
                cell.font = Font(name='Arial', size=10, bold=True)
            elif ci == 3:
                cell.fill = cell_fill('FEF9E7') if eff == FEW_INTERVIEWS_GAP else cell_fill('D5F5E3')
                cell.font = Font(name='Arial', size=9, italic=True)
            else:
                cell.fill = cell_fill(fill_color)

    # ── SHEET 3: Company-wise slot view ──────────────────────────
    ws3 = wb.create_sheet("Slot Grid")
    ws3.freeze_panes = 'B2'
    ws3.sheet_view.zoomScale = 90

    # Header row: companies
    ws3.cell(row=1, column=1, value="Slot").font = Font(bold=True, name='Arial', size=10)
    ws3.cell(row=1, column=1).fill = header_fill(HEADER_BLUE)
    ws3.cell(row=1, column=1).alignment = Alignment(horizontal='center')
    ws3.column_dimensions['A'].width = 8

    for ci, col in enumerate(cols, 2):
        cell = ws3.cell(row=1, column=ci, value=col)
        cell.font      = Font(bold=True, color='FFFFFF', name='Arial', size=9)
        cell.fill      = header_fill(HEADER_BLUE)
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
        ws3.column_dimensions[get_column_letter(ci)].width = 16

    ws3.row_dimensions[1].height = 28

    SESSION_COLORS = {'Morning': 'D6EAF8', 'Afternoon': 'D5F5E3', 'Evening': 'FEF9E7'}

    for row in range(max_len):
        r_excel = row + 2
        session = session_label(row + 1)
        bg      = SESSION_COLORS[session]

        slot_cell = ws3.cell(row=r_excel, column=1, value=row + 1)
        slot_cell.font      = Font(bold=True, name='Arial', size=9)
        slot_cell.fill      = cell_fill('D0D3D4')
        slot_cell.alignment = Alignment(horizontal='center')
        slot_cell.border    = thin_border()

        for ci, col in enumerate(cols, 2):
            val  = grid[col][row]
            cell = ws3.cell(row=r_excel, column=ci, value=val if val else '')
            cell.font      = Font(name='Arial', size=9)
            cell.alignment = Alignment(horizontal='center')
            cell.border    = thin_border()
            cell.fill      = cell_fill(bg) if val else cell_fill('F2F3F4')

    return wb


# ════════════════════════════════════════════════════════════════
#  MAIN
# ════════════════════════════════════════════════════════════════
def main():
    print(f"Reading '{INPUT_FILE}'...")
    start_all = time.time()

    try:
        df = pd.read_excel(INPUT_FILE, header=0)
    except Exception as e:
        print(f"CRITICAL ERROR: {e}")
        return

    cols = list(df.columns)
    original_company_queues = {col: [] for col in cols}
    all_candidates = set()

    for col in cols:
        for cand in df[col].astype(str).str.strip():
            if cand.lower() not in ['nan', 'none', 'null', '']:
                original_company_queues[col].append(cand)
                all_candidates.add(cand)

    print(f"Loaded {len(cols)} companies | {len(all_candidates)} unique candidates\n")

    # Total interview count per candidate across ALL companies
    cand_total_count = defaultdict(int)
    for q in original_company_queues.values():
        for cand in q:
            cand_total_count[cand] += 1

    few = sum(1 for c, n in cand_total_count.items() if n < FEW_INTERVIEWS_THRESHOLD)
    many = len(all_candidates) - few
    print(f"  Gap rule split: {few} candidates use tight gap (< {FEW_INTERVIEWS_THRESHOLD} interviews → gap ≥ {FEW_INTERVIEWS_GAP})")
    print(f"                  {many} candidates use normal gap (≥ {FEW_INTERVIEWS_THRESHOLD} interviews → gap = min_gap)\n")

    combos = list(itertools.product(*PARAM_GRID.values()))
    keys   = list(PARAM_GRID.keys())

    print(f"{'='*65}")
    print(f"  GRID SEARCH  ({len(combos)} parameter combinations)")
    print(f"{'='*65}")
    print(f"  {'#':<4} {'min_gap':<10} {'lookahead':<12} {'attempts':<10} {'violations':<14} {'time'}")
    print(f"  {'-'*63}")

    global_best_schedule   = None
    global_best_violations = float('inf')
    global_best_params     = {}
    results_log            = []

    for idx, combo in enumerate(combos, 1):
        params = dict(zip(keys, combo))
        t0     = time.time()

        schedule, violations = run_scheduler(
            original_company_queues, all_candidates, cols,
            min_gap         = params["min_gap"],
            lookahead_depth = params["lookahead_depth"],
            max_attempts    = params["max_attempts"],
            cand_total_count= cand_total_count,
        )

        elapsed = time.time() - t0
        status  = "✅ PERFECT" if violations == 0 else f"{violations} pts"

        print(f"  {idx:<4} {params['min_gap']:<10} {params['lookahead_depth']:<12} "
              f"{params['max_attempts']:<10} {status:<14} {elapsed:.1f}s")

        results_log.append({**params, "violations": violations, "time_s": round(elapsed, 2)})

        if violations < global_best_violations:
            global_best_violations = violations
            global_best_schedule   = schedule
            global_best_params     = params.copy()

        if violations == 0:
            print(f"\n  🎯 Perfect — stopping early.\n")
            break

    print(f"\n{'='*65}")
    print(f"  BEST PARAMS      : {global_best_params}")
    print(f"  BEST VIOLATIONS  : {global_best_violations}")
    print(f"  TOTAL TIME       : {time.time() - start_all:.1f}s")
    print(f"{'='*65}\n")

    # ── Save main schedule ────────────────────────────────────────
    out_df    = pd.DataFrame(global_best_schedule)
    out_df    = out_df.replace('', np.nan).dropna(how='all').replace(np.nan, '')
    sched_path = safe_save_df(out_df, OUTPUT_SCHEDULE)
    print(f"✅ Final schedule      → '{sched_path}'")

    # ── Save candidate summary ────────────────────────────────────
    summary_wb   = build_candidate_summary(global_best_schedule, global_best_params.get("min_gap", 2), cand_total_count)
    summary_path = safe_save_wb(summary_wb, OUTPUT_SUMMARY)
    print(f"📋 Candidate summary   → '{summary_path}'")

    # ── Save grid log ─────────────────────────────────────────────
    log_path = safe_save_df(pd.DataFrame(results_log), OUTPUT_GRID_LOG)
    print(f"📊 Grid search log     → '{log_path}'\n")


if __name__ == "__main__":
    main()