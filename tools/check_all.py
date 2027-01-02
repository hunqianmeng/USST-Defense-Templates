"""Check all stored decks and all six examples in every indexed design."""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT / "usst-defense"
sys.path.insert(0, str(SKILL / "scripts"))
import build


def main():
    files = sorted(p for p in ROOT.rglob("*") if p.suffix.lower() in {".pptx", ".potx"} and p.is_file())
    for file in files:
        try:
            build.validate(file.read_bytes())
        except Exception as exc:
            raise RuntimeError(file.relative_to(ROOT)) from exc
    print(f"通过结构检查的演示文件共 {len(files)} 份", flush=True)
    total = 0
    for example in ("activity", "shortTalk", "weekly", "pitch", "lesson", "archiveTalk"):
        source = SKILL / "references" / (example + ".json")
        for item in build.MANIFEST["templates"]:
            data = json.loads(source.read_text(encoding="utf-8-sig"))
            try:
                buf, pages, chosen = build.make(data, item["id"])
                if chosen["id"] != item["id"] or build.validate(buf) != pages:
                    raise ValueError("模板编号或页数不符")
            except Exception as exc:
                raise RuntimeError(f"{example} / {item['id']}") from exc
            total += 1
        print(example, total, flush=True)
    print(f"确认 {total} 个示例组合")


if __name__ == "__main__":
    main()
