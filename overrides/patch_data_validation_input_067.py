from pathlib import Path
import ast
p=Path("app.py"); s=p.read_text(encoding="utf-8")
if "LXC_DATA_VALIDATION_INPUT_067" in s: raise SystemExit("Data validation input patch already applied")
anchor=s.find("if __name__")
if anchor<0: raise SystemExit("Cannot locate application startup guard")
runtime=r'''
# LXC_DATA_VALIDATION_INPUT_067
def _lxc_find_data_validation_067(self,coordinate):
    ws=self._sheet()
    for dv in ws.data_validations.dataValidation:
        try:
            if str(coordinate).upper() in dv.sqref:return dv
        except Exception:pass
    return None

def _lxc_validation_list_values_067(self,dv):
    from openpyxl.utils.cell import range_boundaries
    from openpyxl.utils import get_column_letter
    formula=str(dv.formula1 or "").strip()
    if len(formula)>=2 and formula[0]=='"' and formula[-1]=='"':
        return [x.strip() for x in formula[1:-1].split(",")]
    sheet=self._sheet()
    if "!" in formula:
        sheet_name,formula=formula.rsplit("!",1)
        sheet_name=sheet_name.strip("'")
        if sheet_name in self.wb.sheetnames:sheet=self.wb[sheet_name]
    formula=formula.lstrip("=")
    try:
        min_col,min_row,max_col,max_row=range_boundaries(formula.replace("$",""))
        return [str(sheet.cell(r,c).value if sheet.cell(r,c).value is not None else "")
                for r in range(min_row,max_row+1) for c in range(min_col,max_col+1)]
    except Exception:pass
    # Resolve a workbook-scoped defined name, including a simple same-workbook destination.
    try:
        name=self.wb.defined_names.get(formula)
        if name:
            result=[]
            for sheet_name,ref in name.destinations:
                if sheet_name in self.wb.sheetnames:
                    target=self.wb[sheet_name]
                    a,b,c,d=range_boundaries(ref.replace("$",""))
                    result.extend(str(target.cell(r,col).value if target.cell(r,col).value is not None else "")
                                  for r in range(b,d+1) for col in range(a,c+1))
            return result
    except Exception:pass
    return []

def _lxc_validate_cell_input_067(self,coordinate,value,dv=None):
    from datetime import datetime,date
    from openpyxl.utils.datetime import from_excel
    dv=dv or _lxc_find_data_validation_067(self,coordinate)
    if dv is None:return True,""
    text=str(value)
    if text=="" and dv.allow_blank:return True,""
    kind=str(dv.type or "")
    formula1=str(dv.formula1 or "").lstrip("=")
    formula2=str(dv.formula2 or "").lstrip("=")
    try:
        if kind=="list":
            allowed=_lxc_validation_list_values_067(self,dv)
            valid=text in allowed
            message="Giá trị phải nằm trong danh sách cho phép: "+", ".join(allowed[:15])
        elif kind in ("whole","decimal"):
            number=float(text)
            if kind=="whole" and not number.is_integer():raise ValueError
            op=dv.operator or "between"
            low=float(formula1) if formula1 else float("-inf")
            high=float(formula2) if formula2 else float("inf")
            checks={"between":low<=number<=high,"notBetween":not(low<=number<=high),
              "equal":number==low,"notEqual":number!=low,"greaterThan":number>low,
              "lessThan":number<low,"greaterThanOrEqual":number>=low,"lessThanOrEqual":number<=low}
            valid=checks.get(op,False)
            message=f"Giá trị phải thỏa điều kiện {op}: {formula1} {formula2}".strip()
        elif kind=="textLength":
            length=len(text); low=int(formula1 or 0); high=int(formula2 or 0); op=dv.operator or "between"
            checks={"between":low<=length<=high,"notBetween":not(low<=length<=high),
              "equal":length==low,"notEqual":length!=low,"greaterThan":length>low,
              "lessThan":length<low,"greaterThanOrEqual":length>=low,"lessThanOrEqual":length<=low}
            valid=checks.get(op,False); message=f"Độ dài văn bản không đáp ứng điều kiện {op}."
        elif kind=="date":
            candidate=datetime.fromisoformat(text).date()
            def parse_date(raw):
                try:return datetime.fromisoformat(raw).date()
                except Exception:return from_excel(float(raw)).date()
            low=parse_date(formula1) if formula1 else date.min
            high=parse_date(formula2) if formula2 else date.max
            op=dv.operator or "between"
            checks={"between":low<=candidate<=high,"notBetween":not(low<=candidate<=high),
              "equal":candidate==low,"notEqual":candidate!=low,"greaterThan":candidate>low,
              "lessThan":candidate<low,"greaterThanOrEqual":candidate>=low,"lessThanOrEqual":candidate<=low}
            valid=checks.get(op,False); message="Ngày nhập không đáp ứng điều kiện."
        elif kind=="custom":
            evaluator=globals().get("safe_eval_formula")
            if not callable(evaluator):return False,"Bộ tính công thức chưa sẵn sàng để kiểm tra quy tắc tùy chỉnh."
            values={cell.coordinate:cell.value for row in self._sheet().iter_rows() for cell in row if cell.value is not None}
            values[str(coordinate).upper()]=value
            result=evaluator(str(dv.formula1),values)
            if isinstance(result,str):
                normalized=result.strip().upper()
                if normalized in ("FALSE","0","", "#VALUE!","#NAME?","#REF!","#DIV/0!","#NUM!","#N/A"):
                    valid=False
                elif normalized=="TRUE":
                    valid=True
                else:
                    try: valid=float(normalized)!=0
                    except Exception: valid=bool(normalized)
            else:
                valid=bool(result)
            message="Giá trị không đáp ứng công thức kiểm tra tùy chỉnh."
        else:return True,""
        if valid:return True,""
        return (not bool(dv.showErrorMessage),str(dv.error or message))
    except Exception:
        message=str(dv.error or "Giá trị nhập không đúng kiểu hoặc không đáp ứng quy tắc kiểm tra dữ liệu.")
        return (not bool(dv.showErrorMessage),message)

def _lxc_grid_begin_edit_067(self,event=None):
    if event is not None and hasattr(event,"x"):
        try:_lxc_grid_click_v045(self,event)
        except Exception:pass
    coordinate=self.selected_cell
    dv=_lxc_find_data_validation_067(self,coordinate)
    if dv is None or dv.type!="list":
        return _lxc_original_grid_begin_edit_067(self,event)
    try:
        import tkinter as tk
        from tkinter import ttk
        cw,rh,rowhead,colhead=self._lxc_grid_metrics_v048()
        cell=self._sheet()[coordinate]
        x=rowhead+(cell.column-1)*cw-self.grid_canvas.canvasx(0)
        y=colhead+(cell.row-1)*rh-self.grid_canvas.canvasy(0)
        choices=_lxc_validation_list_values_067(self,dv)
        editor=ttk.Combobox(self.grid_canvas,values=choices,state="normal",
            font=(cell.font.name or "Segoe UI",max(8,int((cell.font.sz or 10)*getattr(self,"_zoom_percent",100)/100))))
        self._grid_editor=editor; self._lxc_editor_cell_054=coordinate; self._lxc_editor_finishing_054=False
        editor.insert(0,"" if cell.value is None else str(cell.value))
        self.grid_canvas.create_window(x+cw/2,y+rh/2,window=editor,width=max(40,cw-2),height=max(18,rh-2))
        editor.focus_set(); editor.selection_range(0,"end")
        editor.bind("<Return>",lambda e,owner=editor:_lxc_grid_finish_edit_054(self,True,owner))
        editor.bind("<Escape>",lambda e,owner=editor:_lxc_grid_finish_edit_054(self,False,owner))
        editor.bind("<FocusOut>",lambda e,owner=editor:self.root.after_idle(lambda:_lxc_grid_finish_edit_054(self,True,owner)))
        if dv.showInputMessage and dv.prompt:
            try:self.status.config(text=str(dv.prompt))
            except Exception:pass
    except Exception:
        return _lxc_original_grid_begin_edit_067(self,event)
    return "break"

if "_lxc_grid_begin_edit_054" not in globals():
    _lxc_grid_begin_edit_054=lambda self,event=None:"break"
if "_lxc_grid_finish_edit_054" not in globals():
    _lxc_grid_finish_edit_054=lambda self,save=True,expected_editor=None:"break"
_lxc_original_grid_begin_edit_067=_lxc_grid_begin_edit_054
_lxc_original_grid_finish_edit_067=_lxc_grid_finish_edit_054
def _lxc_grid_finish_edit_054(self,save=True,expected_editor=None):
    if save:
        editor=getattr(self,"_grid_editor",None)
        if editor is not None and (expected_editor is None or editor is expected_editor):
            coordinate=getattr(self,"_lxc_editor_cell_054",self.selected_cell)
            try:value=editor.get()
            except Exception:value=""
            valid,message=_lxc_validate_cell_input_067(self,coordinate,value)
            if not valid:
                from tkinter import messagebox
                messagebox.showerror("Kiểm tra dữ liệu",message,parent=getattr(self,"root",None))
                try:editor.focus_set()
                except Exception:pass
                return "break"
    return _lxc_original_grid_finish_edit_067(self,save,expected_editor)

SpreadsheetApp._lxc_find_data_validation_067=_lxc_find_data_validation_067
SpreadsheetApp._lxc_validation_list_values_067=_lxc_validation_list_values_067
SpreadsheetApp._lxc_validate_cell_input_067=_lxc_validate_cell_input_067
if not hasattr(SpreadsheetApp,"begin_edit"):
    SpreadsheetApp.begin_edit=lambda self,event=None:"break"
SpreadsheetApp._lxc_original_grid_begin_edit_067=SpreadsheetApp.begin_edit
SpreadsheetApp.begin_edit=_lxc_grid_begin_edit_067
SpreadsheetApp._lxc_grid_finish_edit_v048=_lxc_grid_finish_edit_054
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate);p.write_text(candidate,encoding="utf-8")
print("Data validation dropdown and entry enforcement installed")
