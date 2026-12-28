from pathlib import Path
import ast

p = Path("app.py")
s = p.read_text(encoding="utf-8")
if "LXC_FORMULA_DATE_WORKDAY_078" in s:
    raise SystemExit("Date arithmetic patch already applied")

anchor = '            if name == "PRODUCT":'
if anchor not in s:
    raise SystemExit("Formula dispatch anchor missing")

block = r'''
            # LXC_FORMULA_DATE_WORKDAY_078: practical date arithmetic functions.
            if name in ("DAYS", "EDATE", "EOMONTH", "ISOWEEKNUM", "WEEKNUM",
                        "NETWORKDAYS", "WORKDAY"):
                from datetime import date, datetime, time, timedelta
                from calendar import monthrange
                from openpyxl.utils.datetime import from_excel, to_excel

                def _lxc_as_date_078(value):
                    if isinstance(value, datetime): return value.date()
                    if isinstance(value, date): return value
                    return from_excel(float(numeric(value))).date()

                def _lxc_holidays_078(value):
                    if value is None: return set()
                    result = set()
                    for item in flatten([value]):
                        if item not in (None, ""):
                            result.add(_lxc_as_date_078(item))
                    return result

                if name == "DAYS":
                    if len(args) != 2: raise ValueError("DAYS arguments")
                    return (_lxc_as_date_078(args[0]) - _lxc_as_date_078(args[1])).days

                if name in ("EDATE", "EOMONTH"):
                    if len(args) != 2: raise ValueError(name + " arguments")
                    source = _lxc_as_date_078(args[0])
                    months = int(numeric(args[1]))
                    index = source.year * 12 + source.month - 1 + months
                    year, month0 = divmod(index, 12)
                    month = month0 + 1
                    if year < 1 or year > 9999: raise ValueError(name + " bounds")
                    last = monthrange(year, month)[1]
                    if name == "EOMONTH":
                        result = date(year, month, last)
                    else:
                        result = date(year, month, min(source.day, last))
                    return to_excel(result)

                if name in ("ISOWEEKNUM", "WEEKNUM"):
                    if len(args) not in ((1, 2) if name == "WEEKNUM" else (1,)):
                        raise ValueError(name + " arguments")
                    current = _lxc_as_date_078(args[0])
                    if name == "ISOWEEKNUM": return current.isocalendar().week
                    kind = int(numeric(args[1])) if len(args) == 2 else 1
                    if kind == 21: return current.isocalendar().week
                    starts = {1: 6, 2: 0, 11: 0, 12: 1, 13: 2, 14: 3,
                              15: 4, 16: 5, 17: 6}
                    if kind not in starts: raise ValueError("WEEKNUM return_type")
                    first = date(current.year, 1, 1)
                    week_start = first - timedelta(days=(first.weekday() - starts[kind]) % 7)
                    return (current - week_start).days // 7 + 1

                if name == "NETWORKDAYS":
                    if len(args) not in (2, 3): raise ValueError("NETWORKDAYS arguments")
                    start = _lxc_as_date_078(args[0])
                    end = _lxc_as_date_078(args[1])
                    holidays = _lxc_holidays_078(args[2]) if len(args) == 3 else set()
                    sign = 1 if end >= start else -1
                    low, high = (start, end) if sign > 0 else (end, start)
                    count = 0
                    current = low
                    while current <= high:
                        if current.weekday() < 5 and current not in holidays: count += 1
                        current += timedelta(days=1)
                    return sign * count

                if name == "WORKDAY":
                    if len(args) not in (2, 3): raise ValueError("WORKDAY arguments")
                    current = _lxc_as_date_078(args[0])
                    remaining = int(numeric(args[1]))
                    holidays = _lxc_holidays_078(args[2]) if len(args) == 3 else set()
                    direction = 1 if remaining >= 0 else -1
                    while remaining != 0:
                        current += timedelta(days=direction)
                        if current.weekday() < 5 and current not in holidays:
                            remaining -= direction
                    return to_excel(current)
'''
candidate = s.replace(anchor, block + "\n" + anchor, 1)
ast.parse(candidate)
p.write_text(candidate, encoding="utf-8")
print("Date arithmetic functions installed")
