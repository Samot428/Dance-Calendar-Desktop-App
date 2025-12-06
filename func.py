# pure_python_scheduler.py
from math import ceil

def to_minutes(tstr):
    """Convert 'HH:MM' or 'H:M' to minutes since midnight (int)."""
    if not tstr:
        return 0
    token = str(tstr).strip().split()[0]
    parts = token.split(":")
    try:
        h = int(parts[0])
        m = int(parts[1]) if len(parts) > 1 else 0
    except Exception:
        return 0
    return h * 60 + m

def minutes_to_hm(m, wrap=False):
    """Format minutes -> 'HH:MM'. If wrap=False do not modulo 24h (hours may be >23)."""
    hours = int(m) // 60
    mins = int(m) % 60
    if wrap:
        hours = hours % 24
    return f"{hours:02d}:{mins:02d}"

def _truth(v):
    if isinstance(v, bool):
        return v
    if v is None:
        return False
    s = str(v).strip().lower()
    return s in ("true", "1", "yes", "y", "t")

def compute_allowed_starts(data, durations, windows=1, boundaries=False):
    """
    Build allowed global start indices for each pair on an extended timeline.
    Returns: (allowed, times_str_all, times_minutes_all, N, slot_len, window_span)
    - boundaries=False: times are slot starts (N = len(times))
    - boundaries=True: times are boundaries, slots = len(times)-1
    """
    if not data:
        return {}, [], [], 0, 30, 0

    sample = next(iter(data.values()))
    times_str_all = list(sample.keys())
    times_minutes_all = [to_minutes(ts.split()[0]) for ts in times_str_all]

    if boundaries:
        if len(times_minutes_all) < 2:
            return {}, times_str_all, times_minutes_all, 0, 30, 0
        slot_starts = times_minutes_all[:-1]
        slot_labels = times_str_all[:-1]
    else:
        slot_starts = times_minutes_all
        slot_labels = times_str_all

    N = len(slot_starts)
    if N < 1:
        return {}, times_str_all, times_minutes_all, 0, 30, 0

    if N == 1:
        slot_len = 30
    else:
        diffs = [slot_starts[i+1] - slot_starts[i] for i in range(N-1)]
        slot_len = min(diffs) if diffs else 30

    if boundaries:
        window_span = times_minutes_all[-1] - times_minutes_all[0]
    else:
        window_span = (slot_starts[-1] - slot_starts[0]) + slot_len

    total_slots = N * max(1, windows)
    allowed = {}

    for pair, times_map in data.items():
        dur = durations.get(pair, 30)
        req_slots = max(1, ceil(dur / slot_len))

        base_mask = []
        for lbl in slot_labels:
            base_mask.append(_truth(times_map.get(lbl)))

        ext_mask = base_mask * max(1, windows)
        starts = []
        for i in range(0, total_slots - req_slots + 1):
            ok = True
            for k in range(req_slots):
                if not ext_mask[i + k]:
                    ok = False
                    break
            if not ok:
                continue

            win = i // N
            slot_idx = i % N
            abs_start = slot_starts[slot_idx] + win * window_span
            abs_end = abs_start + dur

            if boundaries:
                last_boundary = times_minutes_all[-1] + win * window_span
                if abs_end > last_boundary:
                    continue
            else:
                last_slot_end = slot_starts[-1] + slot_len + win * window_span
                if abs_end > last_slot_end:
                    continue

            starts.append(i)
        allowed[pair] = starts

    return allowed, times_str_all, times_minutes_all, N, slot_len, window_span

def schedule_pairs(data, durations, windows=1, unavailable_slots=None, max_solutions=5, boundaries=False):
    """
    Find up to max_solutions schedules.
    Returns (solutions_list, None) on success or (None, error_message).
    Each solution is a dict: pair -> {start, end, start_index, window, slot_index}
    """
    unavailable_slots = set(unavailable_slots or ())
    allowed, times_str_all, times_minutes_all, N, slot_len, window_span = compute_allowed_starts(
        data, durations, windows=windows, boundaries=boundaries)
    pairs = list(data.keys())

    if N == 0:
        return None, "No time slots available"

    for p in pairs:
        if not allowed.get(p):
            return None, f"Pair {p} has no allowed start"

    pair_start_slots = {}
    for p in pairs:
        d = durations.get(p, 30)
        needed = max(1, ceil(d / slot_len))
        allowed[p] = sorted(allowed[p])
        for s in allowed[p]:
            pair_start_slots[(p, s)] = list(range(s, s + needed))

    ordered_pairs = sorted(pairs, key=lambda x: len(allowed.get(x, [])))
    all_solutions = []
    solution = {}
    used_slots = set()

    def is_conflict(slots):
        for sl in slots:
            if sl in used_slots or sl in unavailable_slots:
                return True
        return False

    def backtrack(idx=0):
        if len(all_solutions) >= max_solutions:
            return
        if idx == len(ordered_pairs):
            all_solutions.append(dict(solution))
            return
        p = ordered_pairs[idx]
        for s in allowed[p]:
            occ = pair_start_slots[(p, s)]
            if is_conflict(occ):
                continue
            for sl in occ:
                used_slots.add(sl)
            solution[p] = s
            backtrack(idx + 1)
            del solution[p]
            for sl in occ:
                used_slots.remove(sl)

    backtrack(0)

    if not all_solutions:
        return None, "No feasible schedule found"

    # Format solutions for caller
    formatted = []
    if boundaries:
        slot_labels_raw = times_str_all[:-1]
        slot_starts = [to_minutes(ts.split()[0]) for ts in times_str_all[:-1]]
    else:
        slot_labels_raw = times_str_all
        slot_starts = [to_minutes(ts.split()[0]) for ts in times_str_all]

    slot_labels = [lbl.strip().split()[0] for lbl in slot_labels_raw]

    for sol in all_solutions:
        out = {}
        for p, s in sol.items():
            win = s // N
            slot_idx = s % N
            base_slot_min = slot_starts[slot_idx]
            # abs_start used internally if needed
            abs_start = base_slot_min + win * window_span
            abs_end = abs_start + durations.get(p, 30)

            # --- CHANGED: compute display end relative to base slot (no window offset) ---
            if windows > 1:
                start_label = slot_labels[slot_idx]
                display_start = f"{start_label} (window {win+1})"
                # end shown as base_slot + duration (local to the slot), keep window label
                display_end = f"{minutes_to_hm((base_slot_min + durations.get(p, 30)) % (24*60), wrap=True)} (window {win+1})"
            else:
                display_start = minutes_to_hm(abs_start, wrap=True)
                display_end = minutes_to_hm(abs_end, wrap=True)

            out[p] = {
                "start": display_start,
                "end": display_end,
                "start_index": s,
                "window": win+1,
                "slot_index": slot_idx
            }
        formatted.append(out)

    return formatted, None
