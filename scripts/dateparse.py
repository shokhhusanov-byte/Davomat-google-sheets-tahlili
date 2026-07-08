import re
from datetime import date, timedelta

EPOCH = date(1899, 12, 30)
TODAY = date(2026, 7, 8)

NUM_RE = re.compile(r'^-?\d+(\.\d+)?$')
DM_RE = re.compile(r'(\d{1,2})[\./](\d{1,2})')

def candidates_for_raw(raw):
    """Return list of (year_or_None, month, day, tag) candidate tuples for a raw header cell value."""
    if raw is None:
        return []
    raw = str(raw).strip()
    if raw == '':
        return []
    cands = []
    if NUM_RE.match(raw):
        f = float(raw)
        serial = int(round(f))
        if serial > 1000:
            try:
                d = EPOCH + timedelta(days=serial)
            except OverflowError:
                return []
            cands.append((d.year, d.month, d.day, 'serial'))
            # swapped month/day of the decoded date
            if d.day <= 12 and d.month <= 31 and d.day != d.month:
                try:
                    d2 = date(d.year, d.day, d.month)
                    cands.append((d2.year, d2.month, d2.day, 'serial_swap'))
                except ValueError:
                    pass
        else:
            # decimal D.MM form e.g. 3.09
            if '.' in raw:
                intpart, fracpart = raw.split('.', 1)
                fracpart = fracpart.rstrip('0')
                if fracpart == '':
                    return []  # just an integer like 3.0, not meaningful as date
                try:
                    day_guess = int(intpart)
                    month_guess = int(fracpart[:2]) if len(fracpart) >= 2 else int(fracpart) * 10
                except ValueError:
                    return []
                if 1 <= month_guess <= 12 and 1 <= day_guess <= 31:
                    cands.append((None, month_guess, day_guess, 'decimal'))
                if 1 <= day_guess <= 12 and 1 <= month_guess <= 31 and day_guess != month_guess:
                    cands.append((None, day_guess, month_guess, 'decimal_swap'))
    else:
        m = DM_RE.search(raw)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if 1 <= b <= 12 and 1 <= a <= 31:
                cands.append((None, b, a, 'text'))       # a=day, b=month
            if 1 <= a <= 12 and 1 <= b <= 31 and a != b:
                cands.append((None, a, b, 'text_swap'))  # b=day, a=month
    return cands


def _expand_with_years(cands, anchor_year):
    out = []
    for (yr, mo, da, tag) in cands:
        # If yr came from decoding an actual Excel date-serial number, trust it as-is
        # (swapping day/month does not change which year the serial encodes). Only when
        # yr is unknown (plain "KK/OO" text cells) do we need to guess candidate years,
        # anchored around the currently-resolved chain.
        year_opts = [yr] if yr is not None else [anchor_year, anchor_year + 1, anchor_year - 1]
        for y in year_opts:
            try:
                dd = date(y, mo, da)
                if dd <= TODAY:
                    out.append((dd, tag))
            except ValueError:
                continue
    return out


def resolve_dates(raw_header_values, day_type, max_gap=70, recovery_gap=400, lookahead_window=6):
    """
    raw_header_values: list of raw strings (in left-to-right column order) for date columns.
    day_type: 'toq' -> weekdays {0,2,4} (Mon/Wed/Fri); 'juft' -> {1,3,5} (Tue/Thu/Sat)
    Returns (resolved_dates, tags) - each same length as input, entries may be None if unresolved.

    Robustness notes:
    - A single bad/typo cell (source text literally says e.g. "17/01" when logically it should
      have been "17/12") must NOT poison every subsequent column. We score every forward candidate
      by (a) whether its weekday matches the expected day_type pattern, and (b) whether it keeps a
      consistent short-gap chain going for the next few columns (lookahead). If the best available
      candidate for a column scores 0 on both counts (wrong weekday AND breaks the forward chain),
      we treat that single column as unresolved and do NOT move the anchor - so the next column can
      still resolve correctly relative to the last good anchor, instead of jumping far into the future
      and stranding every subsequent (now "in the past" relative to the bad anchor) column as unresolved.
    - Only if truly nothing plausible exists anywhere nearby do we fall back to a larger recovery_gap
      search (e.g. for genuine long holiday breaks), still preferring weekday-consistent candidates.
    """
    allowed_wd = {0, 2, 4} if day_type == 'toq' else {1, 3, 5}
    n = len(raw_header_values)
    all_cands = [candidates_for_raw(v) for v in raw_header_values]

    resolved = [None] * n
    tags = [None] * n

    anchor_year = 2025
    for cands in all_cands:
        for (yr, mo, da, tag) in cands:
            if yr is not None:
                anchor_year = yr
                break
        if anchor_year != 2025:
            break

    def score_option(dd, start_index, cap):
        wd_ok = dd.weekday() in allowed_wd
        score = 5 if wd_ok else 0
        cur = dd
        consistent = 0
        for j in range(start_index + 1, min(start_index + 1 + lookahead_window, n)):
            nxt_cands = all_cands[j]
            if not nxt_cands:
                continue
            nxt_opts = _expand_with_years(nxt_cands, cur.year)
            # Only count a forward step as "consistent" if it lands on the expected
            # weekday for this day_type - otherwise a chain of coincidentally-forward
            # but wrong-weekday guesses could falsely look "consistent" and derail
            # the anchor (this was the root cause of cross-contaminating unrelated
            # bad cells with otherwise-good subsequent columns).
            fwd = [(d2, t2) for d2, t2 in nxt_opts
                   if d2 > cur and (d2 - cur).days <= cap and d2.weekday() in allowed_wd]
            if fwd:
                fwd.sort(key=lambda item: (item[0] - cur).days)
                best_next = fwd[0][0]
                consistent += 1
                cur = best_next
            else:
                # try any forward option (even wrong weekday) just to keep the chain
                # moving for lookahead purposes, but don't count it as consistent
                fwd_any = [(d2, t2) for d2, t2 in nxt_opts if d2 > cur and (d2 - cur).days <= cap]
                if fwd_any:
                    fwd_any.sort(key=lambda item: (item[0] - cur).days)
                    cur = fwd_any[0][0]
        score += consistent * 10
        return score

    def pick_best(opts, start_index, cap, current_date):
        best = None
        best_key = None
        for (dd, tag) in opts:
            sc = score_option(dd, start_index, cap)
            gap = (dd - current_date).days if current_date else 0
            key = (sc, -gap)
            if best_key is None or key > best_key:
                best_key = key
                best = (dd, tag)
        return best, (best_key[0] if best_key else 0)

    current_date = None
    for i in range(n):
        cands = all_cands[i]
        if not cands:
            resolved[i] = None
            continue
        ref_year = current_date.year if current_date else anchor_year
        raw_opts = _expand_with_years(cands, ref_year)

        if current_date is None:
            opts = raw_opts
            if not opts:
                resolved[i] = None
                continue
            best, sc = pick_best(opts, i, recovery_gap, current_date)
            resolved[i] = best[0]
            tags[i] = best[1]
            current_date = best[0]
            continue

        close_opts = [(d2, t2) for d2, t2 in raw_opts if 0 < (d2 - current_date).days <= max_gap]
        if close_opts:
            best, sc = pick_best(close_opts, i, max_gap, current_date)
            if sc > 0 or len(close_opts) == 1 and len(raw_opts) == 1:
                # Accept if it scores meaningfully (weekday match or forward-chain consistency),
                # OR if it's genuinely the only interpretation available at all (nothing to compare against).
                pass
            if sc > 0:
                resolved[i] = best[0]
                tags[i] = best[1]
                current_date = best[0]
                continue
            # sc == 0: weekday mismatch AND breaks forward chain -> suspicious, try far_opts instead
            # before giving up, but don't accept this weak close option yet.

        far_opts = [(d2, t2) for d2, t2 in raw_opts if (d2 - current_date).days > max_gap and (d2 - current_date).days <= recovery_gap]
        if far_opts:
            best, sc = pick_best(far_opts, i, recovery_gap, current_date)
            if sc >= 15:
                resolved[i] = best[0]
                tags[i] = best[1]
                current_date = best[0]
                continue

        if close_opts:
            # Fall back to the weak close option only if truly nothing better exists anywhere,
            # so we don't leave a resolvable column blank without reason.
            best, sc = pick_best(close_opts, i, max_gap, current_date)
            # Check whether skipping (leaving unresolved) lets a LATER column reconnect better.
            # Heuristic: peek at next column - if it has a candidate close to current_date (not to
            # this weak guess), skipping is better.
            reconnect_without = False
            if i + 1 < n:
                nxt_cands = all_cands[i + 1]
                nxt_opts_vs_old = [d2 for d2, t2 in _expand_with_years(nxt_cands, current_date.year)
                                    if 0 < (d2 - current_date).days <= max_gap]
                if nxt_opts_vs_old:
                    reconnect_without = True
            if reconnect_without:
                resolved[i] = None
                tags[i] = None
                continue
            else:
                resolved[i] = best[0]
                tags[i] = best[1]
                current_date = best[0]
                continue

        # Nothing plausible close by; leave unresolved and do NOT move the anchor,
        # so subsequent columns can still resolve relative to the last good date.
        resolved[i] = None
        tags[i] = None

    return resolved, tags
