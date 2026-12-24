from pathlib import Path
p=Path("app.py"); s=p.read_text(encoding="utf-8")
if "LXC_DATE_TIME_FUNCTIONS_069" in s: raise SystemExit("Date/time functions already applied")
anchor='            if name == "PRODUCT":'
if anchor not in s: raise SystemExit("Formula dispatch anchor missing")
block=r'''
            # LXC_DATE_TIME_FUNCTIONS_069: Excel-compatible date/time serial subset.
            if name == "DATE":
                if len(args)!=3: raise ValueError("DATE arguments")
                from datetime import date
                from openpyxl.utils.datetime import to_excel
                year,month,day=(int(numeric(x)) for x in args)
                if year<0 or year>9999: raise ValueError("DATE year")
                if year<1900: year+=1900
                # Excel normalizes month overflow/underflow; day overflow is
                # represented as an offset from the first day of the month.
                import calendar
                year += (month-1)//12
                month = (month-1)%12+1
                if year<1 or year>9999: raise ValueError("DATE bounds")
                return to_excel(date(year,month,1)) + day-1
            if name == "TIME":
                if len(args)!=3: raise ValueError("TIME arguments")
                from datetime import time
                from openpyxl.utils.datetime import to_excel
                hour,minute,second=(int(numeric(x)) for x in args)
                if min(hour,minute,second)<0: raise ValueError("TIME bounds")
                total=hour*3600+minute*60+second
                return (total%(24*3600))/(24*3600)
            if name in ("YEAR","MONTH","DAY","HOUR","MINUTE","SECOND","WEEKDAY"):
                if len(args) not in ((1,2) if name=="WEEKDAY" else (1,)):
                    raise ValueError(name+" arguments")
                from datetime import datetime, date, time
                from openpyxl.utils.datetime import from_excel
                raw=args[0]
                if isinstance(raw,(datetime,date)):
                    dt=datetime.combine(raw,time()) if isinstance(raw,date) and not isinstance(raw,datetime) else raw
                else:
                    dt=from_excel(float(numeric(raw)))
                if name=="YEAR": return dt.year
                if name=="MONTH": return dt.month
                if name=="DAY": return dt.day
                if name=="HOUR": return dt.hour
                if name=="MINUTE": return dt.minute
                if name=="SECOND": return dt.second
                kind=int(numeric(args[1])) if len(args)==2 else 1
                if kind==1: return (dt.weekday()+1)%7+1
                if kind==2: return dt.isoweekday()
                if kind==3: return dt.weekday()
                raise ValueError("WEEKDAY return_type")
            if name in ("TODAY","NOW"):
                if len(args)!=0: raise ValueError(name+" arguments")
                from datetime import datetime
                from openpyxl.utils.datetime import to_excel
                current=datetime.now()
                if name=="TODAY": current=current.replace(hour=0,minute=0,second=0,microsecond=0)
                return to_excel(current)
'''
s=s.replace(anchor,block+"\n"+anchor,1)
p.write_text(s,encoding="utf-8")
print("Date/time formula functions installed")
