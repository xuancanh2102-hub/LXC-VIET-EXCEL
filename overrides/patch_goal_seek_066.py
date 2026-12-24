from pathlib import Path
import ast
p=Path("app.py"); s=p.read_text(encoding="utf-8")
if "LXC_GOAL_SEEK_066" in s: raise SystemExit("Goal Seek patch already applied")
anchor=s.find("if __name__")
if anchor<0: raise SystemExit("Cannot locate application startup guard")
runtime=r'''
# LXC_GOAL_SEEK_066
def _lxc_goal_seek_066(self,target_cell,target_value,changing_cell,tolerance=1e-7,max_iterations=120):
    import math
    ws=self._sheet()
    target=ws[str(target_cell).strip().upper()]
    variable=ws[str(changing_cell).strip().upper()]
    if not (isinstance(target.value,str) and target.value.startswith("=")):
        raise ValueError("Ô kết quả phải chứa công thức.")
    if target.coordinate==variable.coordinate:raise ValueError("Ô thay đổi phải khác ô kết quả.")
    try: goal=float(target_value)
    except Exception:raise ValueError("Giá trị mục tiêu phải là số.")
    values={}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None: values[cell.coordinate]=cell.value
    evaluator=globals().get("safe_eval_formula")
    if not callable(evaluator):raise RuntimeError("Bộ tính công thức chưa sẵn sàng.")
    formula=target.value
    try:x0=float(variable.value or 0)
    except Exception:raise ValueError("Ô thay đổi phải có giá trị số ban đầu.")
    def evaluate(x):
        values[variable.coordinate]=float(x)
        result=evaluator(formula,values)
        if isinstance(result,str):
            if result.startswith("#"):raise ValueError("Công thức trả về lỗi: "+result)
            result=float(result)
        number=float(result)
        if not math.isfinite(number):raise ValueError("Kết quả không hữu hạn.")
        return number-goal
    f0=evaluate(x0)
    if abs(f0)<=tolerance:
        return {"value":x0,"iterations":0,"result":goal}
    step=max(1.0,abs(x0)*0.1)
    bracket=None
    left=(x0,f0); right=None
    for _ in range(50):
        candidates=[(x0-step,evaluate(x0-step)),(x0+step,evaluate(x0+step))]
        for candidate in candidates:
            if abs(candidate[1])<=tolerance:
                bracket=(candidate,candidate); break
            if candidate[1]*f0<0:
                bracket=(candidate,left) if candidate[0]<x0 else (left,candidate); break
        if bracket:break
        if candidates[0][1]*candidates[1][1]<0:
            bracket=(candidates[0],candidates[1]);break
        step*=2
    iterations=0
    if bracket:
        lo,hi=bracket
        if lo[0]>hi[0]:lo,hi=hi,lo
        if lo==hi:solution=lo[0]; iterations=1
        else:
            flo,fhi=lo[1],hi[1]
            for iterations in range(1,int(max_iterations)+1):
                mid=(lo[0]+hi[0])/2; fm=evaluate(mid)
                if abs(fm)<=tolerance or abs(hi[0]-lo[0])<=tolerance:
                    solution=mid;break
                if flo*fm<=0:hi=(mid,fm);fhi=fm
                else:lo=(mid,fm);flo=fm
            else:raise ValueError("Không hội tụ trong giới hạn vòng lặp.")
    else:
        x_prev=x0; f_prev=f0; x_curr=x0+(step/2 or 1); f_curr=evaluate(x_curr)
        for iterations in range(1,int(max_iterations)+1):
            if abs(f_curr)<=tolerance:solution=x_curr;break
            denominator=f_curr-f_prev
            if abs(denominator)<1e-15:raise ValueError("Không tìm được hướng hội tụ; hãy thử giá trị ban đầu khác.")
            x_next=x_curr-f_curr*(x_curr-x_prev)/denominator
            if not math.isfinite(x_next):raise ValueError("Thuật toán tìm mục tiêu bị mất ổn định.")
            x_prev,f_prev=x_curr,f_curr; x_curr=x_next; f_curr=evaluate(x_curr)
        else:raise ValueError("Không hội tụ trong giới hạn vòng lặp.")
    if hasattr(self,"_lxc_history_push"):self._lxc_history_push()
    variable.value=float(solution)
    self._dirty=True
    try:
        draw=getattr(self,"_lxc_grid_draw_v048",None)
        if callable(draw):draw()
        self.status.config(text=f"Goal Seek: {variable.coordinate} = {solution:.10g}; {target.coordinate} đạt {goal:g}.")
    except Exception:pass
    return {"value":float(solution),"iterations":iterations,"result":float(goal)}

def _lxc_goal_seek_dialog_066(self):
    from tkinter import simpledialog,messagebox
    target=simpledialog.askstring("Tìm mục tiêu (Goal Seek)","Ô kết quả chứa công thức:",initialvalue=self.selected_cell,parent=self.root)
    if not target:return
    goal=simpledialog.askfloat("Tìm mục tiêu","Giá trị cần đạt:",parent=self.root)
    if goal is None:return
    variable=simpledialog.askstring("Tìm mục tiêu","Ô cần thay đổi:",initialvalue="A1",parent=self.root)
    if not variable:return
    try:
        result=self._lxc_goal_seek_066(target,goal,variable)
        messagebox.showinfo("Tìm mục tiêu",f"Đã hội tụ sau {result['iterations']} vòng.\n{variable.upper()} = {result['value']:.10g}",parent=self.root)
    except Exception as exc:messagebox.showerror("Tìm mục tiêu",str(exc),parent=self.root)

SpreadsheetApp._lxc_goal_seek_066=_lxc_goal_seek_066
SpreadsheetApp._lxc_goal_seek_dialog_066=_lxc_goal_seek_dialog_066
SpreadsheetApp._lxc_goal_seek_original_init_066=SpreadsheetApp.__init__
def _lxc_goal_seek_init_066(self,*args,**kwargs):
    SpreadsheetApp._lxc_goal_seek_original_init_066(self,*args,**kwargs)
    groups=getattr(self,"_lxc_ribbon_commands_v049",None)
    if isinstance(groups,dict):
        data=groups.setdefault("Dữ liệu",[])
        if not any(item[1]=="Tìm mục tiêu (Goal Seek)" for item in data):
            data.append(("◎","Tìm mục tiêu (Goal Seek)",self._lxc_goal_seek_dialog_066))
        refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
        if callable(refresh):refresh()
SpreadsheetApp.__init__=_lxc_goal_seek_init_066
'''
candidate=s[:anchor]+runtime+"\n\n"+s[anchor:]
ast.parse(candidate);p.write_text(candidate,encoding="utf-8")
print("Goal Seek installed")
