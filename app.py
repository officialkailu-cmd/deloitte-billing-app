def detect_multiple_rush_flags(eff_sub_dt, due_ast_dt, cutoff_applied: bool) -> dict:
    """
    Evaluates EVERY rush condition using independent 'if' statements so any number
    of applicable rush conditions (1, 2, 3, 4, or all 5) can apply simultaneously.
    """
    flags = {
        "rush_6_8": False,
        "rush_8_12": False,
        "rush_overnight": False,
        "rush_sat": False,
        "rush_sun": False,
    }
    if not eff_sub_dt or not due_ast_dt:
        return flags

    diff_hours = (due_ast_dt - eff_sub_dt).total_seconds() / 3600.0
    if 0 < diff_hours <= 8:
        flags["rush_6_8"] = True
    if 8 < diff_hours <= 12:
        flags["rush_8_12"] = True

    if cutoff_applied or eff_sub_dt.date() < due_ast_dt.date():
        flags["rush_overnight"] = True

    cur_date = eff_sub_dt.date()
    while cur_date <= due_ast_dt.date():
        if cur_date.weekday() == 5:      # Saturday
            flags["rush_sat"] = True
        if cur_date.weekday() == 6:    # Sunday
            flags["rush_sun"] = True
        cur_date += timedelta(days=1)

    return flags
