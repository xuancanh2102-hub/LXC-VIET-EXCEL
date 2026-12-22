from __future__ import annotations
import argparse, ast, json, platform, re, shutil, sys
from pathlib import Path

INTERESTING = {
    "__init__", "new_workbook", "open_dialog", "open_file", "load_file",
    "save", "save_as", "export_pdf", "add_sheet", "switch_sheet",
    "delete_sheet", "rename_sheet", "format_cell", "find_replace",
    "copy_cell", "paste_cell", "commit_formula", "safe_eval_formula",
    "_display_value", "_build_ui", "render_sheet", "on_select",
    "begin_edit", "clear_cell", "backup", "restore_dialog",
}
def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--output",default="audit")
    args=parser.parse_args()
    root=Path(".").resolve()
    out=root/args.output
    out.mkdir(parents=True,exist_ok=True)
    app_path=root/"app.py"
    source=app_path.read_text(encoding="utf-8")
    tree=ast.parse(source)
    cls=next((n for n in tree.body if isinstance(n,ast.ClassDef) and n.name=="SpreadsheetApp"),None)
    if cls is None:
        raise SystemExit("SpreadsheetApp class missing")
    methods=[]
    snippets={}
    for n in cls.body:
        if isinstance(n,(ast.FunctionDef,ast.AsyncFunctionDef)):
            methods.append({"name":n.name,"line":n.lineno,"end_line":n.end_lineno})
            if n.name in INTERESTING:
                snippets[n.name]=ast.get_source_segment(source,n)
    top_functions=[n.name for n in tree.body if isinstance(n,(ast.FunctionDef,ast.AsyncFunctionDef))]
    tests=[]
    testroot=root/"tests"
    if testroot.exists():
        for f in sorted(testroot.glob("*.py")):
            try:
                t=ast.parse(f.read_text(encoding="utf-8"))
                for n in ast.walk(t):
                    if isinstance(n,(ast.FunctionDef,ast.AsyncFunctionDef)) and n.name.startswith("test_"):
                        tests.append({"file":str(f.relative_to(root)),"name":n.name,"line":n.lineno})
            except Exception as e:
                tests.append({"file":str(f.relative_to(root)),"parse_error":str(e)})
    imports=[]
    for n in ast.walk(tree):
        if isinstance(n,ast.Import):
            imports.extend(a.name for a in n.names)
        elif isinstance(n,ast.ImportFrom):
            imports.append(n.module or "")
    symbols={}
    for name in ("load_workbook","Workbook","save","savefig","PdfPages","csv","json"):
        symbols[name]=sum(1 for n in ast.walk(tree) if isinstance(n,ast.Name) and n.id==name)
    exts=sorted(set(re.findall(r"['\"](\\.[A-Za-z0-9]{2,6})['\"]",source)))
    report={
      "python":sys.version,"platform":platform.platform(),
      "class_methods":methods,"top_level_functions":top_functions,
      "test_cases":tests,"test_count":len(tests),"imports":sorted(set(imports)),
      "symbols":symbols,"detected_extensions":exts,
      "has_openpyxl":any(x.startswith("openpyxl") for x in imports),
      "methods":snippets,
      "source_warnings":[
        "This is a static inventory, not a substitute for real-world Excel round-trip tests.",
        "Features absent from this method/import inventory should not be assumed supported."
      ]
    }
    (out/"compatibility_inventory.json").write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding="utf-8")
    (out/"app.py").write_text(source,encoding="utf-8")
    for f in sorted(testroot.glob("*.py")) if testroot.exists() else []:
        target=out/"tests"/f.name; target.parent.mkdir(parents=True,exist_ok=True); shutil.copy2(f,target)
    for name in ("requirements.txt","README_VI.md","README.md","patch_data.py","patch_tests.py","patch_ui.py","patch_professional_ui.py","patch_ai.py","patch_canvas_grid.py"):
        p=root/name
        if p.is_file(): shutil.copy2(p,out/name)
    print(f"Static compatibility inventory created: {len(methods)} app methods, {len(tests)} test cases")
if __name__=="__main__": main()
