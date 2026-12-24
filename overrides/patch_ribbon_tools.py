from pathlib import Path
import ast, re

p=Path("app.py")
source=p.read_text(encoding="utf-8")
marker="# LXC_RIBBON_TOOLS_058"
if marker in source:
    raise SystemExit("Ribbon tools patch already applied")
anchor=re.search(r"(?m)^if\\s+__name__\\s*==\\s*['\\"]__main__['\\"]\\s*:",source)
if not anchor:
    raise SystemExit("Cannot locate application startup guard")

runtime=r'''
# LXC_RIBBON_TOOLS_058
def _lxc_install_ribbon_tools_058(self):
    groups=getattr(self,"_lxc_ribbon_commands_v049",None)
    if not isinstance(groups,dict):
        return
    formulas=groups.setdefault("Công thức",[])
    data=groups.setdefault("Dữ liệu",[])
    def add_once(items,label,callback,icon):
        if not any(item[1]==label for item in items):
            items.append((icon,label,callback))
    if callable(getattr(self,"name_manager",None)):
        add_once(formulas,"Quản lý vùng tên",self.name_manager,"⌘")
    if callable(getattr(self,"data_validation_manager",None)):
        add_once(data,"Kiểm soát dữ liệu",self.data_validation_manager,"✓")
    refresh=getattr(self,"_lxc_refresh_ribbon_bar_v049",None)
    if callable(refresh):
        refresh()

SpreadsheetApp._lxc_original_init_ribbon_tools_058=SpreadsheetApp.__init__
def _lxc_init_ribbon_tools_058(self,*args,**kwargs):
    SpreadsheetApp._lxc_original_init_ribbon_tools_058(self,*args,**kwargs)
    _lxc_install_ribbon_tools_058(self)
SpreadsheetApp.__init__=_lxc_init_ribbon_tools_058
'''
candidate=source[:anchor.start()]+runtime+"\\n\\n"+source[anchor.start():]
ast.parse(candidate)
p.write_text(candidate,encoding="utf-8")
print("Added Name Manager and Data Validation buttons to the Formula and Data ribbon tabs.")
