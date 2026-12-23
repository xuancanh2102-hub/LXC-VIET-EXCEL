from pathlib import Path
import re, ast

p=Path("app.py")
s=p.read_text(encoding="utf-8")
if "LXC_GRID_FORMAT_INTERACTION_054" in s:
    raise SystemExit("Grid interaction patch already applied")
if "class SpreadsheetApp" not in s:
    raise SystemExit("SpreadsheetApp class missing")

anchor=re.search(r"(?m)^if\s+__name__\s*==\s*['\"]__main__['\"]\s*:",s)
if not anchor:
    raise SystemExit("Cannot locate startup guard")

runtime=r'''
# LXC_GRID_FORMAT_INTERACTION_054
def _lxc_selected_bounds_054(self):
    ws=self._sheet()
    cell=ws[self.selected_cell]
    r1,c1,r2,c2=getattr(self,"_lxc_selection_range_v048",
                        (cell.row,cell.column,cell.row,cell.column))
    return min(r1,r2),min(c1,c2),max(r1,r2),max(c1,c2)

def _lxc_format_range_054(self,kind,value=None):
    from copy import copy
    from openpyxl.styles import PatternFill, Border, Side
    from tkinter import colorchooser, simpledialog, messagebox
    try:
        ws=self._sheet()
        r1,c1,r2,c2=_lxc_selected_bounds_054(self)
        if kind in ("font_color","fill_color") and value is None:
            value=colorchooser.askcolor(parent=self.root)[1]
            if not value: return
            value=value.lstrip("#")
        if kind=="font_size" and value is None:
            value=simpledialog.askinteger("LXC VIET EXCEL","Cỡ chữ (6–72):",
                                          minvalue=6,maxvalue=72,parent=self.root)
            if value is None: return
        if kind=="font_name" and value is None:
            value=simpledialog.askstring("LXC VIET EXCEL","Tên phông chữ:",
                                         initialvalue=ws.cell(r1,c1).font.name or "Arial",
                                         parent=self.root)
            if not value: return
        self._lxc_history_push()
        for row in range(r1,r2+1):
            for col in range(c1,c2+1):
                cell=ws.cell(row,col)
                if kind in ("bold","italic","underline","font_color","font_size","font_name"):
                    font=copy(cell.font)
                    if kind=="bold": font.bold=not bool(font.bold)
                    elif kind=="italic": font.italic=not bool(font.italic)
                    elif kind=="underline": font.underline=None if font.underline else "single"
                    elif kind=="font_color": font.color=value
                    elif kind=="font_size": font.sz=int(value)
                    elif kind=="font_name": font.name=str(value)
                    cell.font=font
                elif kind=="fill_color":
                    cell.fill=PatternFill(fill_type="solid",fgColor=value)
                elif kind in ("align_left","align_center","align_right","wrap"):
                    alignment=copy(cell.alignment)
                    if kind=="wrap": alignment.wrap_text=not bool(alignment.wrap_text)
                    else: alignment.horizontal={"align_left":"left","align_center":"center",
                                                "align_right":"right"}[kind]
                    cell.alignment=alignment
                elif kind=="all_borders":
                    side=Side(style="thin",color="A6B6C6")
                    cell.border=Border(left=side,right=side,top=side,bottom=side)
                elif kind=="number_integer": cell.number_format="#,##0"
                elif kind=="number_decimal": cell.number_format="#,##0.00"
                elif kind=="number_currency": cell.number_format='#,##0" ₫"'
                elif kind=="number_percent": cell.number_format="0.00%"
                elif kind=="number_date": cell.number_format="dd/mm/yyyy"
                else: raise ValueError("Kiểu định dạng chưa được hỗ trợ: "+str(kind))
        self._dirty=True
        if hasattr(self,"_lxc_grid_draw_v048"): self._lxc_grid_draw_v048()
        elif hasattr(self,"_lxc_grid_draw_v045"): self._lxc_grid_draw_v045()
        self.status.config(text=f"Đã định dạng vùng {ws.cell(r1,c1).coordinate}:{ws.cell(r2,c2).coordinate}")
    except Exception as exc:
        messagebox.showerror("LXC VIET EXCEL","Không thể định dạng vùng chọn: "+str(exc),parent=self.root)

def _lxc_format_cell_054(self,kind,value=None):
    return _lxc_format_range_054(self,kind,value)

def _lxc_grid_begin_edit_054(self,event=None):
    # Each editor owns one fixed cell. A stale FocusOut must not affect a new editor.
    try:
        current=getattr(self,"_grid_editor",None)
        if current is not None and current.winfo_exists():
            editor_cell=getattr(self,"_lxc_editor_cell_054",self.selected_cell)
            if editor_cell==self.selected_cell:
                return "break"
            _lxc_grid_finish_edit_054(self,True,current)
        cw,rh,rowhead,colhead=self._lxc_grid_metrics_v048()
        cell=self._sheet()[self.selected_cell]
        target=self.selected_cell
        x=rowhead+(cell.column-1)*cw-self.grid_canvas.canvasx(0)
        y=colhead+(cell.row-1)*rh-self.grid_canvas.canvasy(0)
        editor=__import__("tkinter").Entry(
            self.grid_canvas,
            font=(cell.font.name or "Segoe UI",
                  max(8,int((cell.font.sz or 10)*getattr(self,"_zoom_percent",100)/100))),
            bd=1,relief="solid")
        self._grid_editor=editor
        self._lxc_editor_cell_054=target
        self._lxc_editor_finishing_054=False
        editor.insert(0,"" if cell.value is None else str(cell.value))
        self.grid_canvas.create_window(x+cw/2,y+rh/2,window=editor,
                                       width=max(40,cw-2),height=max(18,rh-2))
        editor.focus_set()
        editor.selection_range(0,"end")
        editor.bind("<Return>",lambda e,owner=editor:_lxc_grid_finish_edit_054(self,True,owner))
        editor.bind("<Escape>",lambda e,owner=editor:_lxc_grid_finish_edit_054(self,False,owner))
        editor.bind("<FocusOut>",lambda e,owner=editor:
            self.root.after_idle(lambda:_lxc_grid_finish_edit_054(self,True,owner)))
    except Exception as exc:
        try:
            from tkinter import messagebox
            messagebox.showerror("LXC VIET EXCEL","Không thể sửa ô: "+str(exc),parent=self.root)
        except Exception: pass
    return "break"

def _lxc_grid_finish_edit_054(self,save=True,expected_editor=None):
    if getattr(self,"_lxc_editor_finishing_054",False): return "break"
    editor=getattr(self,"_grid_editor",None)
    if editor is None or (expected_editor is not None and editor is not expected_editor):
        return "break"
    try:
        if not editor.winfo_exists(): return "break"
        self._lxc_editor_finishing_054=True
        target=getattr(self,"_lxc_editor_cell_054",self.selected_cell)
        if save:
            value=editor.get()
            cell=self._sheet()[target]
            parsed=parse_cell_value(value)
            if cell.value != parsed:
                self._lxc_history_push()
                cell.value=parsed
                self._dirty=True
            if target==self.selected_cell:
                self.formula_var.set(value)
        editor.destroy()
        self._grid_editor=None
        self._lxc_editor_cell_054=None
        self._lxc_grid_draw_v048()
    finally:
        self._lxc_editor_finishing_054=False
    return "break"

def _lxc_build_ui_054(self):
    result=self._lxc_original_build_ui_054()
    try:
        import tkinter as tk
        from tkinter import ttk
        bar=getattr(self,"command_bar",None)
        if bar is not None and bar.winfo_exists() and not getattr(self,"_lxc_format_controls_054",False):
            # Put the selectors inside the command bar itself. A sibling packed
            # into bar.master can silently fail when that parent is grid-managed.
            # The command bar is already a Tk container and owns its own children.
            self._lxc_format_bar_054=tk.Frame(bar,bg="#f5f8fc",
                highlightbackground="#d9e3ed",highlightthickness=1,height=38)
            first=bar.winfo_children()
            if first:
                self._lxc_format_bar_054.pack(side="top",fill="x",before=first[0])
            else:
                self._lxc_format_bar_054.pack(side="top",fill="x")
            self._lxc_format_bar_054.pack_propagate(False)
            ttk.Separator(self._lxc_format_bar_054,orient="vertical").pack(side="left",fill="y",padx=5,pady=5)
            tk.Label(self._lxc_format_bar_054,text="Phông",bg="#f5f8fc",fg="#244f76",
                     font=("Segoe UI",9)).pack(side="left",padx=(5,2))
            self._lxc_font_name_054=ttk.Combobox(self._lxc_format_bar_054,width=18,state="normal",
                values=("Arial","Calibri","Aptos","Times New Roman","Tahoma","Verdana","Segoe UI"))
            self._lxc_font_name_054.set("Arial")
            self._lxc_font_name_054.pack(side="left",padx=3,pady=4)
            self._lxc_font_name_054.bind("<<ComboboxSelected>>",
                lambda e:self.format_cell("font_name",self._lxc_font_name_054.get()))
            self._lxc_font_name_054.bind("<Return>",
                lambda e:self.format_cell("font_name",self._lxc_font_name_054.get()))
            tk.Label(self._lxc_format_bar_054,text="Cỡ chữ",bg="#f5f8fc",fg="#244f76",
                     font=("Segoe UI",9)).pack(side="left",padx=(8,2))
            self._lxc_font_size_054=ttk.Combobox(self._lxc_format_bar_054,width=5,state="readonly",
                values=("8","9","10","11","12","14","16","18","20","24","28","36","48","72"))
            self._lxc_font_size_054.set("10")
            self._lxc_font_size_054.pack(side="left",padx=3,pady=4)
            self._lxc_font_size_054.bind("<<ComboboxSelected>>",
                lambda e:self.format_cell("font_size",int(self._lxc_font_size_054.get())))
            self._lxc_format_controls_054=True
            self._lxc_format_error_054=None
    except Exception as exc:
        self._lxc_format_error_054=repr(exc)
        try: self.status.config(text="Lỗi thanh định dạng: "+str(exc))
        except Exception: pass
    return result

SpreadsheetApp._lxc_selected_bounds_054=_lxc_selected_bounds_054
SpreadsheetApp._lxc_format_range_054=_lxc_format_range_054
SpreadsheetApp.format_cell=_lxc_format_cell_054
SpreadsheetApp.begin_edit=_lxc_grid_begin_edit_054
SpreadsheetApp._lxc_grid_finish_edit_v048=_lxc_grid_finish_edit_054
SpreadsheetApp._lxc_original_build_ui_054=SpreadsheetApp._build_ui
SpreadsheetApp._build_ui=_lxc_build_ui_054
'''
runtime=runtime.replace("from app import parse_cell_value","")
# parse_cell_value is in the same module and is resolved when the method runs.
tree=ast.parse(s)
if not any(isinstance(n,ast.ClassDef) and n.name=="SpreadsheetApp" for n in tree.body):
    raise SystemExit("SpreadsheetApp AST validation failed")
s=s[:anchor.start()]+runtime+"\n\n"+s[anchor.start():]
# Exercise the range formatter without a Tk display so CI verifies the real style mutations.
tests=Path("tests")
tests.mkdir(exist_ok=True)
test_file=tests/"test_grid_interaction.py"
test_source=r'''
import unittest
from types import SimpleNamespace
from unittest.mock import Mock
from openpyxl import Workbook
import app

class GridInteractionTests(unittest.TestCase):
    def setUp(self):
        self.instance=SimpleNamespace()
        self.instance.wb=Workbook()
        self.instance.current_sheet=self.instance.wb.active.title
        self.instance.selected_cell="A1"
        self.instance._lxc_selection_range_v048=(1,1,2,2)
        self.instance._lxc_history_push=Mock()
        self.instance._dirty=False
        self.instance.status=SimpleNamespace(config=Mock())
        self.instance._lxc_grid_draw_v048=Mock()
        self.instance._sheet=lambda:self.instance.wb.active

    def test_font_bold_applies_to_entire_selected_range(self):
        app._lxc_format_range_054(self.instance,"bold")
        for row in self.instance.wb.active.iter_rows(min_row=1,max_row=2,min_col=1,max_col=2):
            for cell in row:
                self.assertTrue(cell.font.bold)
        self.instance._lxc_history_push.assert_called_once()

    def test_font_size_applies_to_entire_selected_range(self):
        app._lxc_format_range_054(self.instance,"font_size",16)
        self.assertEqual(self.instance.wb.active["A1"].font.sz,16)
        self.assertEqual(self.instance.wb.active["B2"].font.sz,16)

    def test_fill_color_applies_to_entire_selected_range(self):
        app._lxc_format_range_054(self.instance,"fill_color","FFCC00")
        self.assertEqual(self.instance.wb.active["A1"].fill.fgColor.rgb[-6:],"FFCC00")
        self.assertEqual(self.instance.wb.active["B2"].fill.fgColor.rgb[-6:],"FFCC00")

    def test_font_family_applies_to_entire_selected_range(self):
        app._lxc_format_range_054(self.instance,"font_name","Arial")
        self.assertEqual(self.instance.wb.active["A1"].font.name,"Arial")
        self.assertEqual(self.instance.wb.active["B2"].font.name,"Arial")

if __name__=="__main__":
    unittest.main()
'''
test_file.write_text(test_source,encoding="utf-8")
p.write_text(s,encoding="utf-8")
print("LXC 0.5.4 range formatting, font controls and guarded cell editor installed")
