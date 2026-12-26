"""Run from the repository root with python -B -m unittest discover -s tests."""
from pathlib import Path
import io
import json
import re
import sys
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT / "usst-defense" / "scripts"))
import build as ppt


def example(name):
    path = ROOT / "usst-defense" / "references" / (name+".json")
    return json.loads(path.read_text(encoding="utf-8-sig"))


def slide(files, n):
    return ppt.xml(files[f"ppt/slides/slide{n}.xml"])


def visible(files, n):
    return "".join(t.text or "" for t in slide(files,n).iter(ppt.q("a:t")))


class BuildTests(unittest.TestCase):
    def make(self, data, idx=None, path=None):
        output,count,record=ppt.make(data,idx,path)
        self.assertEqual(ppt.validate(output), count)
        return ppt.read_zip(io.BytesIO(output)),count,record

    def test_all_50_designs_are_indexed(self):
        designs=ppt.MANIFEST["templates"]
        self.assertEqual([r["id"] for r in designs], [f"{i:02}" for i in range(1,51)])
        self.assertEqual(len(set(d["file"] for d in designs)),50)
        for rec in designs:
            with self.subTest(template=rec["id"]):
                for key in ("id","slug","name"):
                    self.assertEqual(ppt.find_template(rec[key]),rec)
                for prefix in ("general","templates"):
                    self.assertTrue((ROOT/prefix/rec["file"]).is_file())
                self.assertTrue((ROOT/rec["cover"]).is_file())
                self.assertTrue((ROOT/rec["preview"]).is_file())
                with ZipFile(ppt.template_path(rec)) as z:
                    self.assertFalse(any(n.startswith("ppt/media/") for n in z.namelist()))
                    self.assertIsNone(z.testzip())

    def test_topic_only_has_no_thesis_boilerplate(self):
        pkg,count,_=self.make({"title":"本周进展","slides":[{"type":"text","title":"下一步","body":"核查开放时间。"}]})
        self.assertEqual(count,2)
        content=visible(pkg,1)+visible(pkg,2)
        self.assertIn("核查开放时间",content)
        for token in ("论文","答辩","姓名","指导教师","20XX"):
            self.assertNotIn(token,content)

    def test_supplied_general_edition(self):
        data=example("weekly")
        rec=ppt.find_template(4)
        src=ROOT/"general"/rec["file"]
        pkg,count,_=self.make(data,4,src)
        self.assertEqual(count,7)
        self.assertIn(data["title"],visible(pkg,1))
        self.assertIn("学习空间项目组",visible(pkg,1))
        self.assertIn("周四到场率",visible(pkg,4))
        self.assertIn("预约",visible(pkg,5))

    def test_examples(self):
        for name,total in [("activity",7),("shortTalk",3),("weekly",7),("pitch",7),("lesson",8),("archiveTalk",6)]:
            data=example(name)
            with self.subTest(document=name):
                pkg,count,rec=self.make(data)
                self.assertEqual(count,total)
                self.assertIn(data["title"],visible(pkg,1))
                self.assertEqual(data["template"],rec["id"])
                original=ppt.read_zip(ppt.template_path(rec))
                self.assertEqual(pkg["ppt/slideMasters/slideMaster1.xml"],original["ppt/slideMasters/slideMaster1.xml"])
                self.assertFalse(any(k.startswith("ppt/media/") for k in pkg))

    def test_native_data_and_notes(self):
        pkg,_,_=self.make(example("weekly"),1)
        chart=ppt.xml(pkg["ppt/charts/chart4.xml"])
        self.assertIn('Data!$B$2:$B$5',[t.text for t in chart.iter(ppt.q("c:f"))])
        sheet=ppt.read_zip(io.BytesIO(pkg["ppt/embeddings/data4.xlsx"]))
        ws=ppt.xml(sheet["xl/worksheets/sheet1.xml"])
        self.assertEqual(ppt.get(ws,'.//x:c[@r="C5"]/x:v').text,"36")
        self.assertEqual(ppt.get(ws,'.//x:c[@r="B5"]/x:v').text,"45")
        self.assertIsNotNone(ppt.get(slide(pkg,5),".//a:tbl"))
        self.assertIn("完成的范围",pkg["ppt/notesSlides/notesSlide3.xml"].decode())

    def test_toc_pagination_and_targets(self):
        data={"title":"六个章节","toc":True,"slides":[
            {"type":"section","title":f"第 {k} 节"} for k in range(1,7)]}
        pkg,n,_=self.make(data,10)
        self.assertEqual(n,9)
        for k,expected in [(2,{4,5,6,7}),(3,{8,9})]:
            rels=ppt.xml(pkg[f"ppt/slides/_rels/slide{k}.xml.rels"])
            targets={int(re.fullmatch(r"slide(\d+)\.xml",r.get("Target"))[1])
                     for r in rels if r.get("Type").endswith("/slide")}
            self.assertEqual(expected,targets)

    def test_reference_links(self):
        for i in (1,4,26):
            pkg,_,_=self.make(example("lesson"),i)
            rels=ppt.xml(pkg["ppt/slides/_rels/slide7.xml.rels"])
            addresses={r.get("Target") for r in rels if r.get("TargetMode")=="External"}
            self.assertEqual(addresses,{v["url"] for v in example("lesson")["slides"][-1]["entries"]})

    def test_bad_inputs(self):
        bad=[
            {"type":"text","title":"文本","body":"过长的内容"*1000},
            {"type":"points","title":"超过三项","items":[["一","二"]]*4},
            {"type":"table","title":"不等宽","rows":[["a","b"],["c"]]},
            {"type":"chart","title":"缺数值","categories":["a","b"],"series":[{"name":"组一","values":[7]}]},
            {"type":"chart","title":"非有限数","categories":["a","b"],"series":[{"name":"组一","values":[3,float("nan")]}]},
            {"type":"references","title":"不支持的地址","entries":[{"title":"一条资料","url":"file:///test.txt"}]},
            {"type":"text","title":"布尔值","body":"正文","hidden":"false"},
        ]
        for item in bad:
            with self.subTest(page=item["title"]),self.assertRaises(ValueError):
                ppt.make({"title":"测试","slides":[item]},1)
        with self.assertRaises(ValueError):
            ppt.make({"title":"无章节","toc":True,"slides":[{"type":"text","title":"一页","body":"正文"}]})
        with self.assertRaises(ValueError):
            ppt.find_template(51)


if __name__=="__main__":
    unittest.main()
