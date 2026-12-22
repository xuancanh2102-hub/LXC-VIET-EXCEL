from pathlib import Path

p = Path("app.py")
s = p.read_text(encoding="utf-8")

def replace_method(name, next_name, body):
    global s
    start = s.index(f"    def {name}(")
    end = s.index(f"    def {next_name}(", start)
    s = s[:start] + body.rstrip() + "\n\n" + s[end:]

# A Treeview cannot draw true Excel cell borders. Do not fake them with
# separator characters: use clean row bands, clear headers and precise hit testing.
s=s.replace(
    'st.configure("Treeview",background="#fff",fieldbackground="#fff",foreground="#1f2937",rowheight=27,font=("Segoe UI",10))',
    'st.configure("Treeview",background="#ffffff",fieldbackground="#ffffff",foreground="#202d3a",rowheight=29,font=("Segoe UI",10),borderwidth=1,relief="solid")'
)
s=s.replace(
    'st.configure("Treeview.Heading",background="#dcecf9",foreground="#164477",font=("Segoe UI",9,"bold"),padding=(5,7))',
    'st.configure("Treeview.Heading",background="#e4eff8",foreground="#174a78",font=("Segoe UI",9,"bold"),padding=(7,8),relief="raised",borderwidth=1)'
)
s=s.replace(
    'st.map("Treeview",background=[("selected","#b8d9f5")],foreground=[("selected","#12395e")])',
    'st.map("Treeview",background=[("selected","#b7d9f5")],foreground=[("selected","#12395e")])'
)
anchor='        self.tree.tag_configure("title",background="#cfe7fb",foreground="#174a78",font=("Segoe UI",10,"bold"))'
if anchor not in s: raise SystemExit("Missing grid style anchor")
if 'lxc_row_even' not in s:
    s=s.replace(anchor,
        '        self.tree.tag_configure("lxc_row_even",background="#ffffff",foreground="#202d3a")\n'
        '        self.tree.tag_configure("lxc_row_odd",background="#f5f9fd",foreground="#202d3a")\n'+anchor,1)

replace_method("render_sheet","switch_sheet",'''    def render_sheet(self):
        if self.wb is None: return
        cols=["row"]+[col_name(i) for i in range(1,MAX_COLS+1)]
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"]=cols
        self.tree.heading("row",text=""); self.tree.column("row",width=54,stretch=False,anchor="center")
        for name in cols[1:]:
            self.tree.heading(name,text=name)
            self.tree.column(name,width=124,stretch=False,anchor="w")
        ws=self._sheet()
        for r in range(1,MAX_ROWS+1):
            vals=[str(r)]+[self._display_value(ws.cell(r,c).value) for c in range(1,MAX_COLS+1)]
            tags=("lxc_row_even" if r%2==0 else "lxc_row_odd",)
            if r==1 and any(ws.cell(r,c).value for c in range(1,MAX_COLS+1)): tags=("title",)
            elif r==2 and any(ws.cell(r,c).value for c in range(1,MAX_COLS+1)): tags=("header",)
            elif any(str(ws.cell(r,c).value or "").strip().lower() in ("tổng cộng","tổng","total") for c in range(1,4)): tags=("total",)
            self.tree.insert("","end",iid=str(r),values=vals,tags=tags)
        for child in self.tabs.winfo_children(): child.destroy()
        for name in self.wb.sheetnames:
            selected=name==self.current_sheet
            tk.Button(self.tabs,text="▤  "+name,command=lambda n=name:self.switch_sheet(n),
                bg="#ffffff" if selected else "#e7f0f8",fg="#174a78",
                relief="flat",bd=0,font=("Segoe UI",9,"bold" if selected else "normal"),
                padx=15,pady=8,cursor="hand2").pack(side="left",padx=(3,1),pady=3)
        tk.Button(self.tabs,text="＋",width=3,command=self.add_sheet,bg="#e7f0f8",
            fg="#174a78",relief="flat",bd=0,cursor="hand2").pack(side="left",padx=4)
        self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(ws[self.selected_cell].value or ""))
        try:
            active_row=ws[self.selected_cell].row
            self.tree.selection_set(str(active_row)); self.tree.focus(str(active_row)); self.tree.see(str(active_row))
        except Exception: pass
        self.status.config(text=f"Sẵn sàng     |     {self.current_sheet}     |     {self.selected_cell}     |     Zoom 100%")

''')
replace_method("on_select","begin_edit",'''    def on_select(self,event=None):
        if event is None: return
        rowid=self.tree.identify_row(event.y)
        colid=self.tree.identify_column(event.x)
        if not rowid or not colid or colid=="#1": return
        col=int(colid[1:])-1
        if col<1 or col>MAX_COLS: return
        self.selected_cell=f"{col_name(col)}{int(rowid)}"
        self.cell_var.set(self.selected_cell)
        self.formula_var.set(str(self._sheet()[self.selected_cell].value or ""))

''')
p.write_text(s,encoding="utf-8")
print("Clean grid layout and cell selection patch applied")
