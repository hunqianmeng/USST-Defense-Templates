#!/usr/bin/env python3
"""Build a self-contained selector with full-size templates. Only Python 3.9+ required."""
import argparse
import base64
import json
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

ROOT=Path(__file__).resolve().parents[1]
def encode(file):
    return base64.b64encode(file.read_bytes()).decode("ascii")

def compile_selector(out):
    index=json.loads((ROOT/"usst-defense/references/templates.json").read_text("utf-8-sig"))
    files=["NOTICE.md","LICENSE","LICENSE-CODE","SOURCES.md","usst-defense/SKILL.md",
           "usst-defense/agents/openai.yaml","usst-defense/scripts/build.py"]
    files.extend(f.relative_to(ROOT).as_posix() for f in (ROOT/"usst-defense/references").glob("*")
                 if f.name!="templates.json" and f.is_file() and f.suffix in (".md",".json"))
    package={"index":index,"covers":{},"decks":{},"core":{n:encode(ROOT/n) for n in files}}
    for rec in index["templates"]:
        key=rec["id"]
        package["covers"][key]=encode(ROOT/rec["cover"])
        package["decks"][key]=encode(ROOT/"templates"/rec["file"])
    template=Path(__file__).with_name("chooser.in.html").read_text("utf-8-sig")
    payload=json.dumps(package,separators=(",",":"),ensure_ascii=False).replace("<",r"\u003c")
    html=template.replace("__USST_BASE64__",payload)
    out.mkdir(exist_ok=True,parents=True)
    (out/"USST-Chooser.html").write_text(html,"utf8")
    with ZipFile(out/"USST-Chooser.zip","w",ZIP_DEFLATED,compresslevel=5) as z:
        z.writestr("USST-Chooser.html",html.encode("utf8"))
        for name in ("NOTICE.md","LICENSE","LICENSE-CODE","SOURCES.md"):
            z.write(ROOT/name,name)
    print(f"Generated {len(index['templates'])} choices -> {out}")

if __name__=="__main__":
    parser=argparse.ArgumentParser(description="在本地打包上理工 PPT 选款册")
    parser.add_argument("--out",type=Path,default=ROOT/"dist")
    compile_selector(parser.parse_args().out)
