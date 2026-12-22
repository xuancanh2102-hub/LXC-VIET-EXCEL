from pathlib import Path

p = Path("app.py")
s = p.read_text(encoding="utf-8")

def replace_method(name, next_name, body):
    global s
    start = s.index(f"    def {name}(")
    end = s.index(f"    def {next_name}(", start)
    s = s[:start] + body.rstrip() + "\n\n" + s[end:]

# The native Treeview has no Excel-style cell borders. Insert narrow divider
# columns between data columns, with alternating row fills for readability.
s=s.replace(
    'st.configure("Treeview",background="#fff",fieldbackground="#fff",foreground="#1f2937",rowheight=27,font=("Segoe UI",10))',
    'st.configure("Treeview",background="#ffffff",fieldbackground="#ffffff",foreground="#1f2937",rowheight=28,font=("Segoe UI",10),borderwidth=1,relief="solid")'
)
s=s.replace(
    'st.configure("Treeview.Heading",background="#dcecf9",foreground="#164477",font=("Segoe UI",9,"bold"),padding=(5,7))',
    'st.configure("Treeview.Heading",background="#dcecf9",foreground="#164477",font=("Segoe UI",9,"bold"),padding=(5,7),relief="raised",borderwidth=1)'
)
if 'row_grid_even' not in s:
    anchor='        self.tree.tag_configure("title",background="#cfe7fb",foreground="#174a78",font=("Segoe UI",10,"bold"))'
    if anchor not in s: raise SystemExit("Treeview tag anchor missing")
    s=s.replace(anchor, '        self.tree.tag_configure("row_grid_even",background="#ffffff",foreground="#263746")\n        self.tree.tag_configure("row_grid_odd",background="#f7fafd",foreground="#263746")\n'+anchor,1)

replace_method("render_sheet","switch_sheet",'''    def render_sheet(self):
        if self.wb is None: return
        cols=["row"]
        for i in range(1,MAX_COLS+1):
            cols.extend([col_name(i),f"_grid_{i}"])
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"]=cols
        self.tree.heading("row",text=""); self.tree.column("row",width=48,stretch=False,anchor="center")
        for i in range(1,MAX_COLS+1):
            name=col_name(i)
            self.tree.heading(name,text=name)
            self.tree.column(name,width=112,stretch=False,anchor="w")
            divider=f"_grid_{i}"
            self.tree.heading(divider,text="")
            self.tree.column(divider,width=8,stretch=False,anchor="center")
        ws=self._sheet()
        for r in range(1,MAX_ROWS+1):
            vals=[str(r)]
            for c in range(1,MAX_COLS+1):
                vals.append(self._display_value(ws.cell(r,c).value))
                vals.append("│")
            tags=("row_grid_even" if r%2==0 else "row_grid_odd",)
            if r==1 and any(ws.cell(r,c).value for c in range(1,MAX_COLS+1)): tags=("title",)
            elif r==2 and any(ws.cell(r,c).value for c in range(1,MAX_COLS+1)): tags=("header",)
            elif any(str(ws.cell(r,c).value or "").strip().lower() in ("tổng cộng","tổng","total") for c in range(1,4)): tags=("total",)
            self.tree.insert("","end",iid=str(r),values=vals,tags=tags)
        for child in self.tabs.winfo_children(): child.destroy()
        for name in self.wb.sheetnames:
            selected=name==self.current_sheet
            tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),bg="#fff" if selected else "#dceaf7",fg="#174a78",relief="flat",bd=0,font=("Segoe UI",9,"bold" if selected else "normal"),padx=13,pady=7).pack(side="left",padx=(3,1),pady=3)
        tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#dceaf7",fg="#174a78",relief="flat",bd=0).pack(side="left",padx=4)
        self.cell_var.set(self.selected_cell); self.formula_var.set(str(ws[self.selected_cell].value or ""))
        try:
            active_row=ws[self.selected_cell].row
            self.tree.selection_set(str(active_row)); self.tree.focus(str(active_row)); self.tree.see(str(active_row))
        except Exception: pass
        self.status.config(text=f"Sẵn sàng     |     {self.current_sheet}     |     {self.selected_cell}     |     Zoom 100%")

''')
replace_method("on_select","begin_edit",'''    def on_select(self,event=None):
        if event is None: return
        rowid=self.tree.identify_row(event.y); colid=self.tree.identify_column(event.x)
        if not rowid or not colid or colid=="#1": return
        visual_col=int(colid[1:])
        if visual_col%2==1: return
        col=visual_col//2
        if col<1 or col>MAX_COLS: return
        self.selected_cell=f"{col_name(col)}{int(rowid)}"
        self.cell_var.set(self.selected_cell); self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))

''')
p.write_text(s,encoding="utf-8")
print("Excel-like grid separators applied")
