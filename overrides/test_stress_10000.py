"""50,100 deterministic regression assertions for LXC VIET EXCEL 0.5.4."""
import csv, io, tempfile, unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
import app

class _Root:
    def __init__(self): self.clip = ""; self.pending=[]
    def title(self,*args): self.window_title=args[0] if args else ""
    def clipboard_clear(self): self.clip=""
    def clipboard_append(self,v): self.clip=v
    def clipboard_get(self): return self.clip
    def after_idle(self,callback): self.pending.append(callback)
class _Status:
    def config(self,**kwargs): self.text=kwargs.get("text","")
class _Var:
    def __init__(self): self.value=""
    def set(self,v): self.value=v
    def get(self): return self.value
class _Canvas:
    def canvasx(self,v): return v
    def canvasy(self,v): return v
    def create_window(self,*a,**k): return 1
    def focus_set(self): pass
class _Editor:
    creations=0
    def __init__(self,*a,**k): type(self).creations+=1; self.value=""; self.alive=True; self.bindings={}
    def insert(self,_i,v): self.value=str(v)
    def focus_set(self): pass
    def selection_range(self,*a): pass
    def bind(self,event,callback): self.bindings[event]=callback
    def get(self): return self.value
    def destroy(self): self.alive=False
    def winfo_exists(self): return self.alive

def _new_app():
    x=app.SpreadsheetApp.__new__(app.SpreadsheetApp)
    x.root=_Root(); x.status=_Status(); x.lang="vi"; x.path=None
    x.current_sheet="Sheet1"; x.selected_cell="A1"; x.wb=Workbook(); x.wb.active.title="Sheet1"
    x.render_sheet=lambda:None; x.commit_formula=lambda:None; x.tr=lambda k:k
    x._undo_stack=[]; x._redo_stack=[]; x._dirty=False
    return x

class TenThousandRegressionScenarios(unittest.TestCase):
    scenarios=0
    def eq(self,a,b,label):
        type(self).scenarios+=1; self.assertEqual(a,b,msg=label)
    @classmethod
    def tearDownClass(cls):
        super().tearDownClass()
        print(f"[LXC 50.1K] Assertions executed on this shard: {cls.scenarios:,}")

    def test_1500_input_parser_scenarios(self):
        for i in range(1500):
            n=i+1; mode=i%6
            if mode==0: src,exp=str(n),n
            elif mode==1: src,exp=f"{n}.25",float(f"{n}.25")
            elif mode==2: src,exp=f"{n:06d}",f"{n:06d}"
            elif mode==3: src,exp=f"=A{n}+1",f"=A{n}+1"
            elif mode==4: src,exp=("TRUE" if n%2 else "FALSE"),(n%2==1)
            else: src,exp="'"+f"{n:05d}",f"{n:05d}"
            self.eq(app.parse_cell_value(src),exp,f"parser {i}")

    def test_2000_formula_engine_scenarios(self):
        for i in range(200):
            a=(i%97)+3; b=(i%19)+1
            for f,e in [(f"={a}+{b}",a+b),(f"={a}-{b}",a-b),(f"={a}*{b}",a*b),
                        (f"={a*b}/{b}",a),(f"=MOD({a*b},{b+1})",(a*b)%(b+1))]:
                self.eq(round(float(app.safe_eval_formula(f,{})),8),round(float(e),8),f"formula {f}")
        for i in range(50):
            a=(i%97)+1; vals={"A1":a,"A2":a+1,"A3":a+2}; t=f"LXC{i}"
            rounded=round(a/3,2)
            rounded_text=str(int(rounded)) if float(rounded).is_integer() else str(rounded)
            cases=[(f"=SUM(A1:A3)",str(3*a+3)),(f"=AVERAGE(A1:A3)",str(a+1)),
              (f"=MIN(A1:A3)",str(a)),(f"=MAX(A1:A3)",str(a+2)),
              ("=COUNT(A1:A3)","3"),("=COUNTA(A1:A3)","3"),
              ('=IF(A1>0,"OK","NO")',"OK"),(f"=ROUND(A1/3,2)",rounded_text),
              ("=POWER(A1,2)",str(a*a)),("=MOD(A1,3)",str(a%3)),
              (f'=LEFT("{t}",3)',"LXC"),(f'=RIGHT("{t}",1)',str(i)[-1]),
              (f'=UPPER("{t}")',t.upper()),(f'=LOWER("{t}")',t.lower()),
              (f'=TRIM("  A{i}  ")',f"A{i}"),(f"=ABS(-{a})",str(a)),
              (f"=SQRT({a*a})",str(a)),("=AND(TRUE,TRUE)","TRUE"),
              ("=OR(TRUE,FALSE)","TRUE"),("=NOT(FALSE)","TRUE")]
            for f,e in cases: self.eq(str(app.safe_eval_formula(f,vals)),e,f"function {f}")

    def test_2000_formatting_scenarios(self):
        x=SimpleNamespace(wb=Workbook(),current_sheet="Sheet",selected_cell="A1",
          _lxc_selection_range_v048=(1,1,1,1),_lxc_history_push=mock.Mock(),_dirty=False,
          status=SimpleNamespace(config=mock.Mock()),_lxc_grid_draw_v048=mock.Mock())
        x._sheet=lambda:x.wb.active
        kinds=("bold","italic","underline","font_size","font_name","font_color",
               "fill_color","align_center","number_currency","number_percent")
        errors=[]
        with mock.patch.object(app.messagebox,"showerror",side_effect=lambda *a,**k:errors.append(a)):
            for i in range(2000):
                row=i*2+1; x.selected_cell=f"A{row}"; x._lxc_selection_range_v048=(row,1,row+1,2)
                kind=kinds[i%10]; value=None
                if kind=="font_size": value=8+i%40
                elif kind=="font_name": value="Arial" if i%2 else "Calibri"
                elif kind=="font_color": value=f"{i+1:06X}"
                elif kind=="fill_color": value=f"{i+100:06X}"
                app._lxc_format_range_054(x,kind,value)
                cells=[x.wb.active.cell(r,c) for r in (row,row+1) for c in (1,2)]
                if kind=="bold": actual=tuple(c.font.bold for c in cells)
                elif kind=="italic": actual=tuple(c.font.italic for c in cells)
                elif kind=="underline": actual=tuple(c.font.underline for c in cells)
                elif kind=="font_size": actual=tuple(c.font.sz for c in cells)
                elif kind=="font_name": actual=tuple(c.font.name for c in cells)
                elif kind=="font_color": actual=tuple(c.font.color.rgb[-6:] for c in cells)
                elif kind=="fill_color": actual=tuple(c.fill.fgColor.rgb[-6:] for c in cells)
                elif kind=="align_center": actual=tuple(c.alignment.horizontal for c in cells)
                elif kind=="number_currency": actual=tuple(c.number_format for c in cells)
                else: actual=tuple(c.number_format for c in cells)
                expected_value={"bold":True,"italic":True,"underline":"single",
                  "font_size":value if kind=="font_size" else None,
                  "font_name":value if kind=="font_name" else None,
                  "font_color":value if kind=="font_color" else None,
                  "fill_color":value if kind=="fill_color" else None,
                  "align_center":"center","number_currency":'#,##0" ₫"',
                  "number_percent":"0.00%"}[kind]
                self.eq(actual,(expected_value,)*4,f"format whole selected range {kind} {i}")
        self.assertEqual(errors,[],"Formatting must not show errors")

    def test_1500_xlsx_roundtrip_assertions(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            for i in range(125):
                wb=Workbook(); ws=wb.active; ws.title="Sales"
                ws.append(["ID","Item","Qty","Price","Total"])
                ws.append([f"{i+1:06d}","Kính cường lực",i+1,2500+i,"=C2*D2"])
                ws["A1"].font=Font(name="Arial",size=12,bold=True,color="FF0000")
                ws["A1"].fill=PatternFill("solid",fgColor="1F4E78")
                ws["A1"].alignment=Alignment(horizontal="center",vertical="center")
                ws["D2"].number_format='#,##0" ₫"'; ws.merge_cells("G1:H1"); ws["G1"]="Báo cáo"
                ws.freeze_panes="C2"; ws.auto_filter.ref="A1:E2"
                ws.column_dimensions["B"].width=26; ws.row_dimensions[2].height=24
                dv=DataValidation(type="whole",operator="greaterThan",formula1="0")
                ws.add_data_validation(dv); dv.add("C2:C100")
                wb.create_sheet("中文")["B2"]=f"越南-{i}"
                source=root/f"source_{i}.xlsx"; target=root/f"target_{i}.xlsx"
                wb.save(source)
                instance=_new_app()
                with mock.patch.object(app.messagebox,"showerror") as errors, \
                     mock.patch.object(app.messagebox,"showinfo"):
                    instance.open_file(source)
                    opened=(errors.call_count==0)
                    saved=instance.save_to(target)
                result=openpyxl.load_workbook(target,data_only=False); s=result["Sales"]
                checks=[((opened,saved,result.sheetnames,result["中文"]["B2"].value),(True,True,["Sales","中文"],f"越南-{i}")),
                  (s["A2"].value,f"{i+1:06d}"),(s["E2"].value,"=C2*D2"),
                  ((s["A1"].font.name,s["A1"].font.sz,s["A1"].font.bold),("Arial",12.0,True)),
                  (s["A1"].font.color.rgb[-6:],"FF0000"),(s["A1"].fill.fgColor.rgb[-6:],"1F4E78"),
                  (s["A1"].alignment.horizontal,"center"),(s["D2"].number_format,'#,##0" ₫"'),
                  ({str(r) for r in s.merged_cells.ranges},{"G1:H1"}),(s.freeze_panes,"C2"),
                  (s.auto_filter.ref,"A1:E2"),
                  ((s.column_dimensions["B"].width,s.row_dimensions[2].height),(26.0,24.0))]
                self.assertEqual(len(checks),12)
                for actual,expected in checks: self.eq(actual,expected,f"LXC XLSX roundtrip {i}")

    def test_1000_csv_application_roundtrips(self):
        delimiters=[",",";","\t","|"]; encodings=["utf-8-sig","utf-16","cp1258","cp1252"]
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            for i in range(200):
                delimiter=delimiters[i%4]; encoding=encodings[(i//4)%4]
                label="Cafe" if encoding=="cp1252" else ("Kính" if encoding=="cp1258" else "Bình Dương")
                buf=io.StringIO(newline=""); writer=csv.writer(buf,delimiter=delimiter,lineterminator="\n")
                writer.writerow(["Code","Description","Quantity"])
                writer.writerow([f"{i+1:06d}",label,str(i%37+1)])
                src=root/f"in{i}.csv"; out=root/f"out{i}.csv"; src.write_bytes(buf.getvalue().encode(encoding))
                x=app.SpreadsheetApp.__new__(app.SpreadsheetApp)
                x.root=_Root(); x.status=_Status(); x.lang="vi"; x.path=None
                x.current_sheet="Sheet1"; x.selected_cell="A1"; x.wb=Workbook(); x.wb.active.title="Sheet1"
                x.render_sheet=lambda:None; x.commit_formula=lambda:None; x.tr=lambda k:k
                x._undo_stack=[]; x._redo_stack=[]; x._dirty=False
                with mock.patch.object(app.messagebox,"showerror") as err, mock.patch.object(app.messagebox,"showinfo"):
                    x.open_file(src); opened=(err.call_count==0)
                    vals=(x.wb.active["A2"].value,x.wb.active["B2"].value,x.wb.active["C2"].value)
                    saved=x.save_to(out)
                y=app.SpreadsheetApp.__new__(app.SpreadsheetApp)
                y.root=_Root(); y.status=_Status(); y.lang="vi"; y.path=None
                y.current_sheet="Sheet1"; y.selected_cell="A1"; y.wb=Workbook(); y.wb.active.title="Sheet1"
                y.render_sheet=lambda:None; y.commit_formula=lambda:None; y.tr=lambda k:k
                y._undo_stack=[]; y._redo_stack=[]; y._dirty=False
                with mock.patch.object(app.messagebox,"showerror") as err:
                    y.open_file(out); reopened=(err.call_count==0)
                checks=[(opened,True),(vals,(f"{i+1:06d}",label,str(i%37+1))),(saved,True),
                        (reopened,True),((y.wb.active["A2"].value,y.wb.active["B2"].value),(f"{i+1:06d}",label))]
                for actual,expected in checks: self.eq(actual,expected,f"csv {i} {encoding} {delimiter!r}")

    def test_1000_sheet_undo_redo_scenarios(self):
        for i in range(100):
            x=app.SpreadsheetApp.__new__(app.SpreadsheetApp)
            x.root=_Root(); x.status=_Status(); x.lang="vi"; x.path=None
            x.current_sheet="Sheet1"; x.selected_cell="A1"; x.wb=Workbook(); x.wb.active.title="Sheet1"
            x.render_sheet=lambda:None; x.commit_formula=lambda:None; x.tr=lambda k:k
            x._undo_stack=[]; x._redo_stack=[]; x._dirty=False
            x.wb.active["A1"]=f"base-{i}"; x.add_sheet()
            self.eq(x.wb.sheetnames[-1],"Sheet2",f"add {i}")
            self.eq(x.current_sheet,"Sheet2",f"active new {i}")
            x._sheet()["A1"]=f"new-sheet-{i}"; self.eq(x._sheet()["A1"].value,f"new-sheet-{i}",f"write {i}")
            renamed=f"Report{i}"
            with mock.patch.object(app.simpledialog,"askstring",return_value=renamed): x.rename_sheet()
            self.eq(renamed in x.wb.sheetnames,True,f"rename {i}")
            x.switch_sheet("Sheet1"); self.eq(x.current_sheet,"Sheet1",f"switch first {i}")
            x.switch_sheet(renamed); self.eq(x.current_sheet,renamed,f"switch report {i}")
            before=x._sheet()["A1"].value; x._lxc_history_push(); x._sheet()["A1"]=f"after-{i}"
            x.undo(); self.eq(x._sheet()["A1"].value,before,f"undo {i}")
            x.redo(); self.eq(x._sheet()["A1"].value,f"after-{i}",f"redo {i}")
            with mock.patch.object(app.messagebox,"askyesno",return_value=True): x.delete_sheet()
            self.eq(renamed not in x.wb.sheetnames,True,f"delete {i}")
            self.eq(x.current_sheet,"Sheet1",f"active after delete {i}")

    def test_500_range_selection_and_500_double_click_editor_scenarios(self):
        x=_new_app(); x.grid_canvas=_Canvas(); x.cell_var=_Var(); x.formula_var=_Var()
        x._lxc_grid_metrics_v048=lambda:(80,24,44,28); x._lxc_grid_draw_v048=lambda:None
        for i in range(500):
            r1=i*13%1000+1; c1=i*7%26+1; r2=r1+5; c2=c1+3
            click=SimpleNamespace(x=44+(c1-1)*80+2,y=28+(r1-1)*24+2)
            drag=SimpleNamespace(x=44+(c2-1)*80+2,y=28+(r2-1)*24+2)
            app._lxc_grid_click_v048(x,click)
            app._lxc_grid_drag_v048(x,drag)
            actual=(x.selected_cell,x._lxc_selection_range_v048,app._lxc_selected_bounds_054(x))
            expected=(f"{openpyxl.utils.get_column_letter(c2)}{r2}",(r1,c1,r2,c2),(r1,c1,r2,c2))
            self.eq(actual,expected,f"mouse select and drag range {i}")
        x=_new_app(); x.formula_var=_Var(); x.grid_canvas=_Canvas()
        x._lxc_grid_metrics_v048=lambda:(80,24,44,28); x._lxc_grid_draw_v048=lambda:None
        with mock.patch("tkinter.Entry",_Editor):
            for i in range(500):
                x.selected_cell="A1"; x.wb.active["A1"]=f"before-{i}"; x.wb.active["B1"]=f"old-b-{i}"
                x._grid_editor=None; x._lxc_editor_cell_054=None; x.root.pending.clear(); _Editor.creations=0
                first=app._lxc_grid_begin_edit_054(x); editor=x._grid_editor
                second=app._lxc_grid_begin_edit_054(x); same=x._grid_editor is editor
                editor.value=str(i+1)
                stale_focusout=editor.bindings["<FocusOut>"]
                stale_focusout(None)
                x.selected_cell="B1"
                new_result=app._lxc_grid_begin_edit_054(x)
                new_editor=x._grid_editor
                new_editor.value=f"edited-{i}"
                while x.root.pending: x.root.pending.pop(0)()
                new_editor_still_alive=new_editor.winfo_exists()
                app._lxc_grid_finish_edit_054(x,True,new_editor)
                result=(first,second,same,x.wb.active["A1"].value,new_result,
                        new_editor_still_alive,x.wb.active["B1"].value,_Editor.creations)
                expected=("break","break",True,i+1,"break",True,f"edited-{i}",2)
                self.eq(result,expected,f"double click cell ownership and stale FocusOut {i}")

def _additional_input_formula_scenarios(start, stop):
    def test(self):
        # Four separately counted checks for each deterministic input.
        for i in range(start, stop):
            n=i+1
            self.eq(app.parse_cell_value(str(n)),n,f"50.1K integer parser {i}")
            decimal=f"{n}.25"
            self.eq(app.parse_cell_value(decimal),float(decimal),f"50.1K decimal parser {i}")
            formula=f"=A{n}+1"
            self.eq(app.parse_cell_value(formula),formula,f"50.1K formula preservation {i}")
            identifier=f"{n:06d}"
            self.eq(app.parse_cell_value(identifier),identifier,f"50.1K leading-zero identifier {i}")
    return test


# Publish small independent test methods so the 40,100 assertions can be
# scheduled across the Windows shards instead of monopolizing one runner.
for _part in range(9):
    _start = (10025 * _part) // 9
    _stop = (10025 * (_part + 1)) // 9
    _method = _additional_input_formula_scenarios(_start, _stop)
    _method.__name__ = f"test_additional_input_formula_part_{_part + 1:02d}"
    setattr(TenThousandRegressionScenarios, _method.__name__, _method)


SCENARIO_COSTS = {
    "test_1500_input_parser_scenarios": 1500,
    "test_2000_formula_engine_scenarios": 2000,
    "test_2000_formatting_scenarios": 2000,
    "test_1500_xlsx_roundtrip_assertions": 1500,
    "test_1000_csv_application_roundtrips": 1000,
    "test_1000_sheet_undo_redo_scenarios": 1000,
    "test_500_range_selection_and_500_double_click_editor_scenarios": 1000,
}
for _part in range(9):
    _start = (10025 * _part) // 9
    _stop = (10025 * (_part + 1)) // 9
    SCENARIO_COSTS[f"test_additional_input_formula_part_{_part + 1:02d}"] = (_stop - _start) * 4

TenThousandRegressionScenarios.SCENARIO_COSTS = SCENARIO_COSTS

if __name__=="__main__": unittest.main(verbosity=2)
