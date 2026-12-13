"""Preserve fractional elapsed time across whole-day wraps in FEMIo logs."""
from datetime import datetime
import math


def _nearest_duration(delta, wall):
    # The second column is *run age* modulo a day. Its wrap is independent
    # of calendar midnight. The first column has dates but only whole seconds.
    if not math.isfinite(delta) or not math.isfinite(wall) or wall < 0:
        raise ValueError("invalid or reversed run.log timestamps")
    seconds = delta + round((wall - delta) / 86400) * 86400
    if seconds < 0 or abs(seconds - wall) >= 2:
        raise ValueError("inconsistent or reversed run.log elapsed times")
    return round(seconds, 3)


def elapsed_seconds(start_row, end_row):
    try:
        start, end = (datetime.strptime(row[0].strip(), "%Y-%m-%d %H:%M:%S")
                      for row in (start_row, end_row))
        first, last = float(start_row[1]), float(end_row[1])
    except (IndexError, ValueError) as exc:
        raise ValueError("invalid run.log date, time or elapsed seconds") from exc
    if min(first, last) < 0:
        raise ValueError("negative run.log elapsed seconds")
    return _nearest_duration(last - first, (end - start).total_seconds())


def unwrap_timer_elapsed(reported_seconds, wall_seconds):
    """Return the Timer value corrected by whole-day wraps nearest wall time."""
    reported = float(reported_seconds)
    if reported < 0:
        raise ValueError("elapsed seconds cannot be negative")
    return _nearest_duration(reported, wall_seconds)
