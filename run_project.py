"""Run the Project Ekatra data, workbook, report and submission build."""
from pathlib import Path
import subprocess,sys,zipfile,shutil
ROOT=Path(__file__).resolve().parent

def run(script):
    subprocess.run([sys.executable,str(ROOT/script)],cwd=ROOT,check=True)

def package():
    dest=ROOT/"submission"/"Project_Ekatra_Final_Submission.zip"
    include=["README.md","requirements.txt","run_project.py","sql","src","docs","outputs","submission"]
    inputs=[p.name for p in ROOT.glob("*.csv")]+[p.name for p in ROOT.glob("*.xlsx")]+[p.name for p in ROOT.glob("*.pdf")]+["README.txt"]
    with zipfile.ZipFile(dest,"w",zipfile.ZIP_DEFLATED,compresslevel=7) as z:
        for item in include:
            p=ROOT/item
            if p.is_file(): z.write(p,p.relative_to(ROOT))
            elif p.is_dir():
                for f in p.rglob("*"):
                    if f.is_file() and f.resolve()!=dest.resolve() and not any(x in f.parts for x in ["__pycache__"]): z.write(f,f.relative_to(ROOT))
        for name in inputs:
            p=ROOT/name
            if p.exists(): z.write(p,p.relative_to(ROOT))
    with zipfile.ZipFile(dest) as z:
        bad=z.testzip()
        if bad: raise RuntimeError(f"Final submission archive failed CRC check at {bad}")
    print(f"Created {dest} ({dest.stat().st_size:,} bytes)")

def sync_submission_docs():
    target=ROOT/"submission"/"docs"; target.mkdir(parents=True,exist_ok=True)
    for p in (ROOT/"docs").rglob("*"):
        if p.is_file() and p.suffix.lower() in {".md",".csv",".sql",".png"}:
            dest=target/p.relative_to(ROOT/"docs"); dest.parent.mkdir(parents=True,exist_ok=True); shutil.copy2(p,dest)
    for folder in ["src","sql"]:
        target_dir=ROOT/"submission"/folder; target_dir.mkdir(parents=True,exist_ok=True)
        for p in (ROOT/folder).glob("*.py" if folder=="src" else "*.sql"): shutil.copy2(p,target_dir/p.name)
    shutil.copy2(ROOT/"requirements.txt",ROOT/"submission"/"requirements.txt")
    shutil.copy2(ROOT/"README.md",ROOT/"submission"/"README.md")

def finish():
    run(Path("src")/"generate_ingest.py")
    run(Path("src")/"build_submission.py")
    run(Path("src")/"validate_outputs.py")
    sync_submission_docs()
    package()
    run(Path("src")/"validate_outputs.py")
    sync_submission_docs()
    package()

def main():
    if "--package-only" in sys.argv:
        finish(); return
    run(Path("src")/"pipeline.py")
    run(Path("src")/"deliverables.py")
    finish()

if __name__=="__main__": main()
