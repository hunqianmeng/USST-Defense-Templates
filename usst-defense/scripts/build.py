#!/usr/bin/env python3
"""Fill a USST PowerPoint design from UTF-8 JSON. Python 3.9+, standard library only."""
import argparse
import copy
import io
import json
import math
import os
from pathlib import Path
import posixpath
import re
import sys
import tempfile
import unicodedata
import uuid
from xml.etree import ElementTree as E
from zipfile import ZipFile, ZIP_DEFLATED, BadZipFile

ROOT = Path(__file__).resolve().parents[1]
INDEX = ROOT / "references" / "templates.json"
BASE = "http://schemas.openxmlformats.org/"
NS = {
    "p":BASE+"presentationml/2006/main", "a":BASE+"drawingml/2006/main",
    "c":BASE+"drawingml/2006/chart", "r":BASE+"officeDocument/2006/relationships",
    "rel":BASE+"package/2006/relationships", "ct":BASE+"package/2006/content-types",
    "x":BASE+"spreadsheetml/2006/main",
    "a16":"http://schemas.microsoft.com/office/drawing/2014/main",
    "p14":"http://schemas.microsoft.com/office/powerpoint/2010/main",
    "a14":"http://schemas.microsoft.com/office/drawing/2010/main",
    "dc":"http://purl.org/dc/elements/1.1/",
    "cp":BASE+"package/2006/metadata/core-properties",
    "ep":BASE+"officeDocument/2006/extended-properties",
}
for key, uri in NS.items():
    E.register_namespace(key, uri)
MS = "application/vnd.openxmlformats-officedocument."
PPT = MS+"presentationml."
XL = MS+"spreadsheetml."
UNIT = 12700
MANIFEST = json.loads(INDEX.read_text(encoding="utf-8-sig"))
def q(tag):
    ns, name = tag.split(":")
    return "{"+NS[ns]+"}"+name
def node(tag, **attrs):
    return E.Element(q(tag), {q(k) if ":" in k else k:str(v) for k,v in attrs.items()})
def add(parent, tag, **attrs):
    child = node(tag, **attrs)
    parent.append(child)
    return child
def get(root,path):
    return root.find(path,NS)
def many(root,path):
    return root.findall(path,NS)
def raw(root):
    return E.tostring(root, encoding="utf-8",xml_declaration=True)
def require(cond, msg):
    if not cond:
        raise ValueError(msg)
def txt(x):
    if x is None:
        return ""
    require(isinstance(x,(str,int,float)) and not isinstance(x,bool), "文字字段只接受字符串或数值")
    require(not isinstance(x,float) or math.isfinite(x),"文字字段不接受无穷大或 NaN")
    s=str(x).strip().replace("\r\n","\n").replace("\r","\n")
    require(not re.search(r"[\x00-\x08\x0B\x0C\x0E-\x1F]",s),"请移除文本中的控制字符")
    return s
def must_text(v,label):
    val=txt(v)
    require(bool(val), "请填写"+label)
    return val
def xml(data):
    return E.fromstring(data)
def name_of(shape):
    a=get(shape,".//p:cNvPr")
    return a.get("name","") if a is not None else ""
def relationship(rel, key, kind, target, external=False):
    a=add(rel,"rel:Relationship",Id=key,Type=NS["r"]+"/"+kind,Target=target)
    if external:
        a.set("TargetMode","External")
def override(types,path,mime):
    add(types,"ct:Override",PartName="/"+path,ContentType=mime)
def recolor(el,color):
    sf=add(el,"a:solidFill")
    add(sf,"a:srgbClr",val=color.lstrip("#"))
def suid():
    return "{"+str(uuid.uuid4()).upper()+"}"
def fresh_ids(root):
    for e in root.iter(q("a16:creationId")):
        e.set("id",suid())
    for e in root.iter(q("p14:creationId")):
        e.set("val",str(uuid.uuid4().int % (2**32-1)))
def find_template(key):
    k=str(key).strip().casefold()
    if k.isdigit():
        k=f"{int(k):02d}"
    for rec in MANIFEST["templates"]:
        if k in [rec["id"],rec["name"].casefold(),rec["slug"].casefold()]:
            return rec
    raise ValueError(f"没有找到模板 {key}。请用 --list 查看编号")
def template_path(rec, supplied=None):
    if supplied:
        p=Path(supplied)
        require(p.is_file(),f"找不到模板文件 {p}")
        return p
    for folder in (ROOT/"assets"/"templates",ROOT.parent/"templates",Path.cwd()/"templates",Path.cwd()):
        p=folder / rec["file"]
        if p.is_file():
            return p
    raise ValueError(f"找不到 {rec['file']}。可解压完整离线包，或使用 --template-file 指定空白 PPTX")
def read_zip(p):
    with ZipFile(p) as z:
        return {n:z.read(n) for n in z.namelist() if not n.endswith("/")}
def zipbytes(files):
    stream=io.BytesIO()
    with ZipFile(stream,"w",compression=ZIP_DEFLATED,compresslevel=6) as z:
        for path, data in files.items():
            z.writestr(path,data)
    return stream.getvalue()
def box(sh):
    t=get(sh,"./p:spPr/a:xfrm")
    require(t is not None,"版式缺少占位框位置")
    o=get(t,"a:off")
    r=get(t,"a:ext")
    return [int(o.get("x")),int(o.get("y")),int(r.get("cx")),int(r.get("cy"))]
def width(s):
    # Approximate CJK and Latin glyph advance in em. Reserve space for font substitution.
    return sum(1.02 if unicodedata.east_asian_width(c) in "WF" else
               .32 if c in " iIl.,:;|!' " else .91 if c in "WM@%" else
               .68 if c.isupper() or c.isdigit() else .57 for c in s)
def wrap(s,limit):
    result=[]
    closing="，。、！？）》】；：.,);:!?%’”"
    for line in s.split("\n"):
        text=line.strip()
        while width(text)>limit:
            cut=0
            remaining=limit
            for ch in text:
                remaining-=width(ch)
                if remaining<0:
                    break
                cut+=1
            if cut<1:
                return None
            if cut<len(text) and text[cut].isascii() and text[cut-1].isascii():
                k=text.rfind(" ",0,cut+1)
                if k>cut*.56:
                    cut=k
            while cut>2 and (text[cut:cut+1] in closing or text[cut-1] in "（《【“"):
                cut-=1
            if not text[:cut].strip():
                return None
            result.append(text[:cut].rstrip())
            text=text[cut:].lstrip()
        result.append(text)
    return result
def sizes(s,w,h,base,minimum,one=False):
    # Prefer the source type size. Balance two-line headings when both lines fit.
    selected=None
    for d in range(round(base*2),max(1,math.ceil(minimum*2))-1,-1):
        pt=d/2
        maxlines=max(1,int((h+.4)/(pt*1.30)))
        cap=w/(pt*1.035)
        if one:
            maxlines=1
        if width(s.replace("\n",""))>cap*maxlines+.1:
            continue
        lines=wrap(s,cap)
        if lines is None or len(lines)>maxlines:
            continue
        if len(lines)==2 and "\n" not in s and width(lines[-1])<.56*width(lines[0]):
            for f in (1.04,1.10,1.20,1.28):
                balanced=wrap(s,min(cap,width(s)*f/2))
                if balanced and len(balanced)==2:
                    lines=balanced
                    break
        selected=(pt,lines)
        break
    return selected
def set_text(sh, value, slide_no=0, is_note=False):
    body=get(sh,"p:txBody")
    if body is None:
        return
    v=txt(value)
    key=name_of(sh)
    p=get(body,"a:p")
    pp=get(p,"a:pPr") if p is not None else None
    r=get(p,"a:r/a:rPr") if p is not None else None
    if r is None:
        r=get(body,".//a:defRPr")
    rp=copy.deepcopy(r) if r is not None else node("a:rPr",sz=1800,lang="zh-CN")
    rp.tag=q("a:rPr")
    lines=v.split("\n")
    if not is_note:
        x,y,w,h=box(sh)
        pt=float(rp.get("sz",1800))/100
        label=key.startswith(("页码","章节名称","答辩类别","图注","目录序号","步骤序号","章节序号"))
        minimum=min(pt,10 if label else 12)
        if key in ("论文题目","致谢语"):
            minimum=min(20,pt)
        choice=sizes(v,w/UNIT,h/UNIT,pt,minimum,label)
        require(choice is not None,
                f"第 {slide_no} 页「{key}」放不下这段文字，请精简或拆页。原文 {v[:42]}")
        size,lines=choice
        rp.set("sz",str(round(size*100)))
        prop=get(body,"a:bodyPr")
        if prop is not None:
            prop.set("wrap","square")
            for child in list(prop):
                if child.tag in [q("a:noAutofit"),q("a:normAutofit"),q("a:spAutoFit")]:
                    prop.remove(child)
            add(prop,"a:normAutofit")
    for item in many(body,"a:p"):
        body.remove(item)
    for i,line in enumerate(lines):
        para=add(body,"a:p")
        if pp is not None:
            spec=copy.deepcopy(pp)
            if not is_note:
                for nm in ("a:lnSpc","a:spcBef","a:spcAft"):
                    for n0 in many(spec,nm):
                        spec.remove(n0)
                ls=node("a:lnSpc")
                add(ls,"a:spcPct",val=100000)
                spec.insert(0,ls)
                de=get(spec,"a:defRPr")
                if de is not None:
                    de.set("sz",rp.get("sz","1800"))
            para.append(spec)
        run=add(para,"a:r")
        run.append(copy.deepcopy(rp))
        add(run,"a:t").text=line
        end=copy.deepcopy(rp)
        end.tag=q("a:endParaRPr")
        para.append(end)
def join_fields(items,sep="　　"):
    return sep.join(txt(v) for v in items if txt(v))
def frame(sh, kind, uri, rect=None):
    left,top,w,h=rect or box(sh)
    f=node("p:graphicFrame")
    nv=add(f,"p:nvGraphicFramePr")
    meta=copy.deepcopy(get(sh,".//p:cNvPr"))
    nv.append(meta)
    add(nv,"p:cNvGraphicFramePr")
    ph=copy.deepcopy(get(sh,".//p:nvPr"))
    ftype=get(ph,"p:ph")
    if ftype is not None:
        ftype.set("type",kind)
    nv.append(ph)
    tr=add(f,"p:xfrm")
    add(tr,"a:off",x=left,y=top)
    add(tr,"a:ext",cx=w,cy=h)
    g=add(f,"a:graphic")
    return f,add(g,"a:graphicData",uri=uri)


def new_table(slot,slide,rec,num):
    values=slide.get("rows",[])
    require(isinstance(values,list) and 2<=len(values)<=8 and all(isinstance(row,list) for row in values),
            f"第 {num} 页表格需含表头和 1 至 7 行数据")
    n,m=len(values),len(values[0])
    require(2<=m<=7 and all(len(r)==m for r in values),f"第 {num} 页表格列数必须相同，建议 2 至 7 列")
    arr=[[txt(cell) for cell in row] for row in values]
    ratios=slide.get("widths") or [min(18, max(5,max(width(row[c]) for row in arr)))**.68 for c in range(m)]
    require(isinstance(ratios,list) and len(ratios)==m and all(type(x) in (int,float) and math.isfinite(x) and x>0 for x in ratios),
            f"第 {num} 页 widths 应与列数一致且为正数")
    x,y,w,h=box(slot)
    # A full-width results table retains the original margins and vertical centre.
    ht=int(min((n*68+12)*UNIT,320*UNIT))
    y=max(124*UNIT,min(int(y+(h-ht)/2),int(460*UNIT-ht)))
    out,container=frame(slot,"tbl",BASE+"drawingml/2006/table",(x,y,w,ht))
    table=add(container,"a:tbl")
    add(table,"a:tblPr",firstRow="1")
    grid=add(table,"a:tblGrid")
    ws=[round(a/sum(ratios)*w) for a in ratios]
    ws[-1]=w-sum(ws[:-1])
    for wi in ws:
        add(grid,"a:gridCol",w=wi)
    heights=[ht//n]*n
    heights[-1]+=ht-sum(heights)
    accent,ink,muted,secondary,rule,other,pale,deep,sun=rec["colors"]
    highlight=slide.get("highlight")
    require(highlight is None or isinstance(highlight,int) and 1<=highlight<n,
            f"第 {num} 页 highlight 对应表头之后的数据行，从 1 起")
    target=17.0 if m<=4 else 15.0
    data=[]
    for rowid,row in enumerate(arr):
        for j,word in enumerate(row):
            a=sizes(word,ws[j]/UNIT-18,heights[rowid]/UNIT-8,target,10.5)
            require(a is not None, f"第 {num} 页表格第 {rowid+1} 行第 {j+1} 列过长，可调 widths 或拆表")
            target=min(target,a[0])
    for ri,row in enumerate(arr):
        tr=add(table,"a:tr",h=heights[ri])
        for j,cell in enumerate(row):
            tc=add(tr,"a:tc")
            b=add(tc,"a:txBody")
            add(b,"a:bodyPr",anchor="ctr",wrap="square")
            add(b,"a:lstStyle")
            para=add(b,"a:p")
            ppr=add(para,"a:pPr",algn="l" if j==0 or width(cell)>11 else "ctr")
            add(ppr,"a:buNone")
            run=add(para,"a:r")
            rp=add(run,"a:rPr",lang="zh-CN",sz=round(target*100),b=int(ri==0 or ri==highlight))
            recolor(rp,"FFFFFF" if ri==0 else deep if ri==highlight else ink)
            for attr in ["latin","ea","cs"]:
                add(rp,"a:"+attr,typeface="Microsoft YaHei")
            add(run,"a:t").text=cell
            add(para,"a:endParaRPr",lang="zh-CN",sz=round(target*100))
            cp=add(tc,"a:tcPr",marL=8*UNIT,marR=8*UNIT,marT=2*UNIT,marB=2*UNIT,anchor="ctr")
            for side in "LRTB":
                line=add(cp,"a:ln"+side,w=7800)
                if side in "TB":
                    recolor(line,accent if ri==0 or ri==n-1 and side=="B" else rule)
                else:
                    add(line,"a:noFill")
            recolor(cp,accent if ri==0 else pale if ri==highlight else "F6F8F9" if ri%2==0 else "FFFFFF")
    return out

def book(categories,series):
    """Minimal embedded .xlsx. User strings are inline strings, never cell formulas."""
    types=node("ct:Types")
    add(types,"ct:Default",Extension="rels",ContentType="application/vnd.openxmlformats-package.relationships+xml")
    add(types,"ct:Default",Extension="xml",ContentType="application/xml")
    override(types,"xl/workbook.xml",XL+"sheet.main+xml")
    override(types,"xl/worksheets/sheet1.xml",XL+"worksheet+xml")
    top=node("rel:Relationships")
    relationship(top,"rId1","officeDocument","xl/workbook.xml")
    rel=node("rel:Relationships")
    relationship(rel,"rId1","worksheet","worksheets/sheet1.xml")
    wb=node("x:workbook")
    add(add(wb,"x:sheets"),"x:sheet",name="Data",sheetId=1,**{"r:id":"rId1"})
    sheet=node("x:worksheet")
    add(sheet,"x:dimension",ref="A1:"+chr(65+len(series))+str(len(categories)+1))
    add(add(sheet,"x:cols"),"x:col",min=1,max=1+len(series),width=24,customWidth=1)
    data=add(sheet,"x:sheetData")
    rows=[["类别"]+[entry["name"] for entry in series]]
    rows.extend([[cat]+[entry["values"][i] for entry in series] for i,cat in enumerate(categories)])
    for i,vals in enumerate(rows,1):
        row=add(data,"x:row",r=i)
        for k,v in enumerate(vals):
            ref=chr(65+k)+str(i)
            if isinstance(v,str):
                cell=add(row,"x:c",r=ref,t="inlineStr")
                add(add(cell,"x:is"),"x:t").text=v
            else:
                add(add(row,"x:c",r=ref),"x:v").text=str(v)
    return zipbytes({"[Content_Types].xml":raw(types),"_rels/.rels":raw(top),
                     "xl/workbook.xml":raw(wb),"xl/_rels/workbook.xml.rels":raw(rel),
                     "xl/worksheets/sheet1.xml":raw(sheet)})

def graph_text(root,size=1150):
    b=add(root,"c:txPr")
    add(b,"a:bodyPr")
    add(b,"a:lstStyle")
    p=add(b,"a:p")
    rp=add(add(p,"a:pPr"),"a:defRPr",sz=size)
    recolor(rp,"344252")
    for f in ["latin","ea"]:
        add(rp,"a:"+f,typeface="Microsoft YaHei")
    add(p,"a:endParaRPr",lang="zh-CN")

def new_chart(slot,slide,rec,num,files,types,rels):
    kind=slide.get("kind","bar")
    require(kind in ("line","bar"),f"第 {num} 页图表 kind 只支持 line 与 bar")
    require(isinstance(slide.get("categories"),list) and isinstance(slide.get("series"),list),f"第 {num} 页请用数组填写 categories 与 series")
    labels=[must_text(i,"类别") for i in slide.get("categories",[])]
    m=len(labels)
    series=copy.deepcopy(slide.get("series",[]))
    require(2<=m<=15 and 1<=len(series)<=5, f"第 {num} 页图表需 2 至 15 个类别，1 至 5 个系列")
    require(all(width(i)<=(10 if m<=6 else 6) for i in labels),f"第 {num} 页类别过长，请缩写横轴名称")
    for data in series:
        require(isinstance(data,dict) and isinstance(data.get("values"),list),f"第 {num} 页系列需含 name 和 values 数组")
        data["name"]=must_text(data.get("name"),"系列名称")
        vals=data.get("values",[])
        require(len(vals)==m and all(type(v) in (float,int) and math.isfinite(v) for v in vals),
                f"第 {num} 页每个系列必须为每个类别提供一个有限数值")
        require(all(float(format(v,".15g"))==v for v in vals),f"第 {num} 页数据超出 Excel 的 15 位精度，请按实际有效位数舍入")
    chartpath=f"ppt/charts/chart{num}.xml"
    bookpath=f"ppt/embeddings/data{num}.xlsx"
    override(types,chartpath,MS+"drawingml.chart+xml")
    override(types,bookpath,XL+"sheet")
    relationship(rels,"rIdChart","chart","../charts/chart%d.xml"%num)
    r=node("rel:Relationships")
    relationship(r,"rIdData","package",f"../embeddings/data{num}.xlsx")
    files[f"ppt/charts/_rels/chart{num}.xml.rels"]=raw(r)
    files[bookpath]=book(labels,series)
    f,container=frame(slot,"chart",NS["c"])
    add(container,"c:chart",**{"r:id":"rIdChart"})
    cs=node("c:chartSpace")
    add(cs,"c:lang",val="zh-CN")
    ch=add(cs,"c:chart")
    add(ch,"c:autoTitleDeleted",val=1)
    plot=add(ch,"c:plotArea")
    add(plot,"c:layout")
    diagram=add(plot,"c:"+kind+"Chart")
    if kind=="bar":
        add(diagram,"c:barDir",val="col")
    add(diagram,"c:grouping",val="clustered" if kind=="bar" else "standard")
    add(diagram,"c:varyColors",val=0)
    colors=[rec["colors"][0],rec["colors"][5],"318A74","754E9D","C28A2D"]
    decimals=slide.get("decimals",1)
    require(type(decimals)==int and 0<=decimals<=6,"decimals 取 0 至 6 的整数")
    fmt="0"+("."+"0"*decimals if decimals else "")
    def ref(el,formula,vals,style="str"):
        nr=add(el,"c:"+style+"Ref")
        add(nr,"c:f").text=formula
        cache=add(nr,"c:"+style+"Cache")
        if style=="num":
            add(cache,"c:formatCode").text=fmt
        add(cache,"c:ptCount",val=len(vals))
        for point,v in enumerate(vals):
            add(add(cache,"c:pt",idx=point),"c:v").text=str(v)
    for k,data in enumerate(series):
        letter=chr(66+k)
        c=colors[k]
        ser=add(diagram,"c:ser")
        add(ser,"c:idx",val=k)
        add(ser,"c:order",val=k)
        ref(add(ser,"c:tx"),"Data!$"+letter+"$1",[data["name"]])
        style=add(ser,"c:spPr")
        if kind=="bar":
            recolor(style,c)
            add(add(style,"a:ln"),"a:noFill")
        else:
            recolor(add(style,"a:ln",w=33020),c)
            mk=add(ser,"c:marker")
            add(mk,"c:symbol",val=["circle","diamond","square","triangle","star"][k])
            add(mk,"c:size",val=7)
            ms=add(mk,"c:spPr")
            recolor(ms,c)
            recolor(add(ms,"a:ln"),c)
        ref(add(ser,"c:cat"),"Data!$A$2:$A$"+str(m+1),labels)
        ref(add(ser,"c:val"),f"Data!${letter}$2:${letter}${m+1}",data["values"],"num")
        if kind=="line":
            add(ser,"c:smooth",val=0)
    if slide.get("labels",kind=="bar" and len(series)==1 and m<9):
        lab=add(diagram,"c:dLbls")
        add(lab,"c:numFmt",formatCode=fmt,sourceLinked=0)
        graph_text(lab,1100)
        add(lab,"c:dLblPos",val="outEnd" if kind=="bar" else "t")
        for key in ["showLegendKey","showVal","showCatName","showSerName","showPercent","showBubbleSize"]:
            add(lab,"c:"+key,val=1 if key=="showVal" else 0)
    if kind=="bar":
        add(diagram,"c:gapWidth",val=82)
    for aid in (101,102):
        add(diagram,"c:axId",val=aid)
    for cat in (True,False):
        ax=add(plot,"c:catAx" if cat else "c:valAx")
        add(ax,"c:axId",val=101 if cat else 102)
        add(add(ax,"c:scaling"),"c:orientation",val="minMax")
        add(ax,"c:delete",val=0)
        add(ax,"c:axPos",val="b" if cat else "l")
        if not cat:
            gl=add(ax,"c:majorGridlines")
            recolor(add(add(gl,"c:spPr"),"a:ln",w=8500),"D6DFE4")
            if slide.get("unit"):
                at=add(ax,"c:title")
                rt=add(add(at,"c:tx"),"c:rich")
                add(rt,"a:bodyPr",rot=-5400000)
                add(rt,"a:lstStyle")
                run=add(add(rt,"a:p"),"a:r")
                runprops=add(run,"a:rPr",lang="zh-CN",sz=1150)
                add(runprops,"a:ea",typeface="Microsoft YaHei")
                add(run,"a:t").text=txt(slide["unit"])
                add(at,"c:overlay",val=0)
            add(ax,"c:numFmt",formatCode="General",sourceLinked=0)
        add(ax,"c:majorTickMark",val="none")
        add(ax,"c:minorTickMark",val="none")
        add(ax,"c:tickLblPos",val="low")
        graph_text(ax,1100)
        add(ax,"c:crossAx",val=102 if cat else 101)
        add(ax,"c:crosses",val="autoZero")
        if cat:
            add(ax,"c:auto",val=1)
            add(ax,"c:lblAlgn",val="ctr")
            add(ax,"c:lblOffset",val=100)
        else:
            add(ax,"c:crossBetween",val="between" if kind=="bar" else "midCat")
    legend=add(ch,"c:legend")
    add(legend,"c:legendPos",val="b")
    add(legend,"c:overlay",val=0)
    graph_text(legend,1150)
    add(ch,"c:plotVisOnly",val=1)
    add(ch,"c:dispBlanksAs",val="gap")
    sp=add(cs,"c:spPr")
    add(sp,"a:noFill")
    add(add(sp,"a:ln"),"a:noFill")
    add(add(cs,"c:externalData",**{"r:id":"rIdData"}),"c:autoUpdate",val=0)
    files[chartpath]=raw(cs)
    return f


ROLES={
    "cover":"答辩封面","toc":"汇报提纲","section":"章节过渡","text":"通栏内容",
    "columns":"双栏比较","points":"结论与讨论","plan":"后续计划","steps":"技术路线",
    "formula":"方法与公式","table":"结果数据表","chart":"数据与趋势","references":"参考文献","thanks":"致谢"
}
# Accept the optional general-purpose edition as input too. Both editions use one geometry.
LAYOUT_ALIASES={
    "汇报封面":"答辩封面","阶段小结":"结论与讨论","后续安排":"后续计划",
    "实施步骤":"技术路线","工作方法":"方法与公式","进展明细":"结果数据表","资料来源":"参考文献"
}
FIELD_ALIASES={
    "汇报主题":"论文题目","汇报类型":"答辩类别","汇报人":"答辩人",
    "所属团队":"指导教师","汇报人信息":"答辩人与导师","单位与日期":"院系与日期"
}
def standard_field(tag):
    for before,after in [("资料序号","文献序号"),("资料标题","文献题名"),
                         ("出处与日期","出版信息"),("资料链接","文献链接")]:
        if tag.startswith(before):
            return tag.replace(before,after,1)
    return FIELD_ALIASES.get(tag,tag)

def references(p,num,first,val,links):
    entries=p.get("entries")
    first_no=p.get("start",1)
    require(isinstance(entries,list) and 1<=len(entries)<=2,
            f"第 {num} 页 references 需要 1 至 2 条 entries，更多条目请另起一页")
    require(type(first_no)==int and 1<=first_no<=98,"start 应为 1 至 98 的整数")
    for j,item in enumerate(entries,1):
        require(isinstance(item,dict),f"第 {num} 页引用条目应为对象")
        number=j+first_no-1
        val["文献序号"+str(j)]=f"[{number}]"
        title=must_text(item.get("title"),"引用标题")
        author=txt(item.get("author"))
        detail=txt(item.get("detail"))
        url=txt(item.get("url"))
        if url:
            from urllib.parse import urlsplit
            parts=urlsplit(url)
            require(parts.scheme in ("https","http") and parts.hostname and not parts.username and
                    not any(ch.isspace() for ch in url),f"第 {num} 页引用只支持有效的 HTTP(S) 地址")
        if first:
            val["作者"+str(j)]=author
            val["文献题名"+str(j)]=title
            val["出版信息"+str(j)]=detail
            if url:
                val["文献链接"+str(j)]="查看原文"
                links["文献链接"+str(j)]=url
                links["文献题名"+str(j)]=url
        else:
            val["来源作者"+str(j)]=join_fields([author,detail]," · ")
            val["来源题名"+str(j)]=title
            if url:
                links["来源题名"+str(j)]=url

def layout_map(src):
    layouts={}
    for path,b in src.items():
        match=re.fullmatch(r"ppt/slideLayouts/slideLayout([0-9]+)\.xml",path)
        if match:
            name=get(xml(b),"p:cSld").get("name","").strip()
            key=re.sub(r"^\d+\s+","",name)
            layouts[LAYOUT_ALIASES.get(key,key)]=int(match.group(1))
    return layouts
def plan_pages(data):
    require(isinstance(data,dict),"输入文件应是一个 JSON 对象")
    title=must_text(data.get("title"),"汇报标题 title")
    require(type(data.get("toc",False))==bool, "toc 请使用 true 或 false")
    items=data.get("slides")
    require(isinstance(items,list) and items,"slides 至少需要一页正文")
    require(len(items)<=300,"请将超过 300 页的内容分卷制作")
    content=[]
    groups=[]
    active=""
    for j,item in enumerate(items,1):
        require(isinstance(item,dict),f"第 {j} 个正文页应为对象")
        p=copy.deepcopy(item)
        kind=p.get("type","points")
        require(kind in ROLES and kind not in ("cover","toc"),f"不支持正文类型 {kind}")
        p["type"]=kind
        require(type(p.get("hidden",False))==bool, f"第 {j} 个正文页的 hidden 请使用 true 或 false")
        p["title"]=must_text(p.get("title","谢谢" if kind=="thanks" else None),f"第 {j} 个正文页的 title")
        sec=txt(p.get("section",p["title"] if kind=="section" else active))
        if sec and (kind=="section" or sec!=active):
            groups.append((sec,txt(p.get("summary","")),len(content)))
        active=sec
        p["_section"]=active
        p["_n"]=len(groups)
        content.append(p)
    closing=data.get("closing",None)
    if closing and content[-1]["type"]!="thanks":
        content.append({"type":"thanks","title":must_text(closing,"closing"),"_section":"","_n":0})
    pages=[{"type":"cover","title":title,"notes":data.get("notes","")}]
    if data.get("toc",False):
        require(groups and groups[0][2]==0,"toc 开启时请在首个正文页写 section，或放置一个 section 类型的章节页")
        count=math.ceil(len(groups)/4)
        for k in range(count):
            entries=[(f"{i+1:02d}",a,b,2+count+n) for i,(a,b,n) in enumerate(groups) if i//4==k]
            suffix=f"  {k+1}/{count}" if count>1 else ""
            pages.append({"type":"toc","title":txt(data.get("toc_title","汇报提纲"))+suffix,"_entries":entries})
    return pages+content

def layout_values(data,p,num,first):
    kind=p["type"]
    caption=txt(p.get("source",""))
    sec=p.get("_section","")
    part=p.get("_n",0)
    title=p["title"]
    val={"页面标题":title,"页码":str(num),"图注与来源":caption,
         "章节名称":(f"{part:02d}　"+sec if sec else "")}
    links={}
    author=txt(data.get("author"))
    presenter=txt(data.get("presenter")) or (join_fields([data.get("author_label","汇报人"),author],"　") if author else "")
    coach=txt(data.get("advisor"))
    if coach:
        coach=join_fields([data.get("advisor_label","指导教师"),coach],"　")
    if kind=="cover":
        details=txt(data.get("details")) or join_fields([data.get("team"),data.get("college"),data.get("major"),data.get("date")])
        val.update({"论文题目":title,"答辩类别":data.get("occasion",""),"答辩人":presenter,"指导教师":coach,
                    "院系与日期":details,"答辩人与导师":join_fields([presenter,coach])})
    if kind=="thanks":
        tail=txt(p.get("subtitle",data.get("endline",presenter)))
        val.update({"致谢语":title,"答辩人":tail,"答辩人与导师":tail})
    if kind=="toc":
        for j,(index,heading,summary,dest) in enumerate(p["_entries"],1):
            val[f"目录序号{j}"]=index
            val[f"目录标题{j}"]=heading
            val[f"目录提要{j}"]=summary
            for key in ["目录序号","目录标题","目录提要"]:
                links[key+str(j)]=dest
    if kind=="section":
        val.update({"章节序号":p.get("number",f"{part:02d}"),"章节标题":title,
                    "章节导语":p.get("summary",""),"章节附注":caption})
    if kind=="text":
        val["内容1"]=must_text(p.get("body"),"body")
    if kind=="columns":
        val["内容1"]=must_text(p.get("left"),"left")
        val["内容2"]=must_text(p.get("right"),"right")
    if kind in ("points","plan","steps"):
        items=p.get("items")
        maximum=4 if kind=="steps" else 3
        require(isinstance(items,list) and 1<=len(items)<=maximum,
                f"第 {num} 页 {kind} 需要 1 至 {maximum} 个条目，多余内容应另起一页")
        for j,pair in enumerate(items,1):
            require(isinstance(pair,list) and len(pair)==2,f"第 {num} 页 items 每项为 [小标题, 说明]")
            a,b=pair
            val[f"条目序号{j}"]=val[f"步骤序号{j}"]=f"{j:02d}"
            val[f"条目标题{j}"]=val[f"路线环节{j}"]=must_text(a,"小标题")
            val[f"条目内容{j}"]=val[f"环节说明{j}"]=txt(b)
        if first and kind=="steps":
            val["方法说明"]=p.get("comment","")
    if kind=="formula":
        val["核心公式"]=must_text(p.get("equation"),"equation")
        val["公式释义"]=txt(p.get("meaning",""))
        terms=p.get("terms",[])
        require(isinstance(terms,list) and len(terms)<=3 and all(isinstance(z,list) and len(z)==2 for z in terms),
                f"第 {num} 页 terms 可写最多三组 [符号, 解释]")
        if first:
            val["算例条件"]=txt(p.get("condition",""))
            val["算例"]=txt(p.get("example","")) or join_fields([txt(a)+" "+txt(b) for a,b in terms],"　")
        else:
            for j,(a,b) in enumerate(terms,1):
                val[f"定义名称{j}"]=txt(a)
                val[f"定义释义{j}"]=txt(b)
    if kind=="chart":
        val.update({"关键指标":p.get("metric",""),"结果数值":p.get("value",""),"结果说明":p.get("insight","")})
    if kind=="table":
        val["表格结论"]=p.get("comment","")
    if kind=="references":
        references(p,num,first,val,links)
    return val,links

def validate(data):
    files=read_zip(io.BytesIO(data))
    pages=0
    for name,payload in files.items():
        require(not name.endswith((".bin",".exe",".vba")),"模板含有不可用的二进制扩展")
        if not name.endswith((".xml",".rels")):
            continue
        tree=xml(payload)
        if name.endswith(".rels"):
            folder=posixpath.dirname(posixpath.dirname(name))
            for rel in tree:
                if rel.get("TargetMode")=="External":
                    require(rel.get("Type").endswith("/hyperlink") and
                            rel.get("Target","").startswith(("https://","http://")),"不允许外部文件依赖")
                    continue
                target=posixpath.normpath(posixpath.join(folder,rel.get("Target"))).lstrip("/")
                require(target in files,f"缺失文件 {target}")
        elif re.fullmatch(r"ppt/slides/slide\d+\.xml",name):
            pages+=1
            rkey="ppt/slides/_rels/"+name.rsplit("/",1)[1]+".rels"
            ids={r.get("Id") for r in xml(files[rkey])}
            for el in tree.iter():
                for attr in ("id","embed","link"):
                    rid=el.get(q("r:"+attr))
                    require(not rid or rid in ids, f"{name} 存在无效引用 {rid}")
    require(pages==len(many(xml(files["ppt/presentation.xml"]),"p:sldIdLst/p:sldId")),"页数和页面关系不一致")
    return pages

def make(data,override_id=None,supplied=None):
    """Build the presentation in memory. An invalid deck never overwrites an existing file."""
    rec=find_template(override_id or data.get("template") or MANIFEST["templates"][0]["id"])
    name=rec["name"]
    base=template_path(rec,supplied)
    source=read_zip(base)
    require(b"presentationml.presentation.main+xml" in source["[Content_Types].xml"],
            "请使用 templates 目录中与编号一致的空白 .pptx")
    require(not any(p.startswith(("ppt/embeddings/","ppt/media/")) for p in source),
            "请使用 templates 目录中的空白 .pptx，勿选示例或自行插图后的演示稿")
    require(name in source["ppt/slideMasters/slideMaster1.xml"].decode("utf-8-sig"),"所选文件与模板编号不一致")
    layout=layout_map(source)
    pages=plan_pages(data)
    files={n:b for n,b in source.items() if not n.startswith(("ppt/slides/","ppt/notesSlides/"))}
    types=xml(source["[Content_Types].xml"])
    for item in list(types):
        if item.get("PartName","").startswith(("/ppt/slides/","/ppt/notesSlides/")):
            types.remove(item)
    pre=xml(source["ppt/presentation.xml"])
    prels=xml(source["ppt/_rels/presentation.xml.rels"])
    for el in list(prels):
        if el.get("Type","").endswith("/slide"):
            prels.remove(el)
    lst=get(pre,"p:sldIdLst")
    lst.clear()
    idx=0
    for num,p in enumerate(pages,1):
        kind=p["type"]
        label=ROLES[kind]
        if label not in layout and kind=="plan":
            label="结论与讨论"
        require(label in layout,f"模板缺少 {label} 版式")
        layout_no=layout[label]
        generic=kind in ("text","columns")
        old=3 if generic else layout_no
        slide=xml(source[f"ppt/slides/slide{old}.xml"])
        tree=get(slide,"p:cSld/p:spTree")
        if generic:
            origin=xml(source[f"ppt/slideLayouts/slideLayout{layout_no}.xml"])
            for item in list(tree)[2:]:
                tree.remove(item)
            for sh in many(origin,"p:cSld/p:spTree/p:sp"):
                ph=get(sh,".//p:ph")
                if ph is None:
                    continue
                ph.attrib.pop("hasCustomPrompt",None)
                if name_of(sh).startswith("内容"):
                    ph.set("type","body")
                    for rp in many(sh,".//a:rPr")+many(sh,".//a:defRPr"):
                        rp.set("sz","1900")
                tree.append(sh)
        get(slide,"p:cSld").set("name",p["title"].replace("\n"," ")[:95])
        slide.attrib.pop("show",None)
        if p.get("hidden",False):
            slide.set("show","0")
            idx+=1
        rels=node("rel:Relationships")
        relationship(rels,"rL","slideLayout",f"../slideLayouts/slideLayout{layout_no}.xml")
        relationship(rels,"rN","notesSlide",f"../notesSlides/notesSlide{num}.xml")
        fields,links=layout_values(data,p,num,rec["id"]=="01")
        if data.get("toc") and kind not in ("cover","toc","thanks"):
            links["章节名称"]=2+max(0,(p["_n"]-1)//4)
        if kind=="toc":
            # Keep long custom headings clear of the first item in side-by-side layouts.
            candidates={name_of(s):s for s in many(tree,"p:sp")}
            heading=candidates.get("页面标题")
            first=candidates.get("目录序号1")
            if heading is not None and first is not None:
                x,y,w,h=box(heading)
                fx,fy,fw,fh=box(first)
                if x<fx and fy<y+h and y<fy+fh and fx-x>=120*UNIT:
                    get(heading,"p:spPr/a:xfrm/a:ext").set("cx",str(min(w,fx-x-22*UNIT)))
        for j,sh in enumerate(list(tree)[2:]):
            tag=standard_field(name_of(sh))
            if tag=="数据图表" and kind=="chart":
                tree.remove(sh)
                tree.append(new_chart(sh,p,rec,num,files,types,rels))
                continue
            if tag=="数据表格" and kind=="table":
                tree.remove(sh)
                tree.append(new_table(sh,p,rec,num))
                continue
            if get(sh,"p:txBody") is None:
                continue
            value=fields.get(tag,"")
            if not txt(value):
                tree.remove(sh)
                continue
            set_text(sh,value,num)
            meta=get(sh,".//p:cNvPr")
            for oldlink in many(meta,"a:hlinkClick"):
                meta.remove(oldlink)
            target=links.get(tag)
            if target:
                key=f"rJump{j}"
                if isinstance(target,str):
                    relationship(rels,key,"hyperlink",target,True)
                    meta.insert(0,node("a:hlinkClick",tooltip="查看原文",**{"r:id":key}))
                    continue
                relationship(rels,key,"slide",f"slide{target}.xml")
                meta.insert(0,node("a:hlinkClick",action="ppaction://hlinksldjump",
                                   tooltip="前往目录" if target<num else "前往对应页面",**{"r:id":key}))
        fresh_ids(slide)
        sname=f"ppt/slides/slide{num}.xml"
        files[sname]=raw(slide)
        files[f"ppt/slides/_rels/slide{num}.xml.rels"]=raw(rels)
        override(types,sname,PPT+"slide+xml")
        notes=xml(source[f"ppt/notesSlides/notesSlide{old}.xml"])
        for sh in many(notes,".//p:sp"):
            ph=get(sh,".//p:ph")
            if ph is None:
                continue
            if ph.get("type")=="body":
                msg=txt(p.get("notes"))
                if kind=="references":
                    details=[]
                    for index,entry in enumerate(p["entries"],p.get("start",1)):
                        details.append(join_fields([f"[{index}]",entry.get("author"),entry["title"],
                                                    entry.get("detail"),entry.get("url")]," "))
                    msg=join_fields([msg,*details],"\n")
                if kind=="cover":
                    original="\n".join(t.text or "" for t in many(sh,"p:txBody/a:p/a:r/a:t"))
                    original=original.replace("上海理工大学非官方答辩模板","上海理工大学非官方演示模板")
                    credit=("版式改编自 hunqianmeng 的上海理工大学 PPT 模板集。"
                            "原创部分采用 CC BY 4.0，校徽和校名另依学校规定使用。"
                            "\nhttps://github.com/hunqianmeng/USST-Defense-Templates"
                            "\nhttps://creativecommons.org/licenses/by/4.0/")
                    msg=join_fields([msg,original,credit],"\n\n")
                set_text(sh,msg,num,True)
            if ph.get("type")=="sldNum":
                for t in many(sh,".//a:t"):
                    t.text=str(num)
        fresh_ids(notes)
        npath=f"ppt/notesSlides/notesSlide{num}.xml"
        files[npath]=raw(notes)
        override(types,npath,PPT+"notesSlide+xml")
        nr=node("rel:Relationships")
        relationship(nr,"rS","slide",f"../slides/slide{num}.xml")
        relationship(nr,"rM","notesMaster","../notesMasters/notesMaster1.xml")
        files[f"ppt/notesSlides/_rels/notesSlide{num}.xml.rels"]=raw(nr)
        rid=f"rPage{num}"
        add(lst,"p:sldId",id=num+255,**{"r:id":rid})
        relationship(prels,rid,"slide",f"slides/slide{num}.xml")
    files["[Content_Types].xml"]=raw(types)
    files["ppt/presentation.xml"]=raw(pre)
    files["ppt/_rels/presentation.xml.rels"]=raw(prels)
    # Document properties refer only to this presentation, never to the source example.
    core=node("cp:coreProperties")
    add(core,"dc:title").text=txt(data["title"])
    add(core,"dc:creator").text=txt(data.get("author")) or "USST Presentation Templates"
    add(core,"dc:description").text="USST Presentation Templates · "+rec["name"]
    files["docProps/core.xml"]=raw(core)
    app=xml(files["docProps/app.xml"])
    for key,count in (("Slides",len(pages)),("Notes",len(pages)),("HiddenSlides",idx)):
        t=get(app,"ep:"+key)
        if t is not None:
            t.text=str(count)
    files["docProps/app.xml"]=raw(app)
    output=zipbytes(files)
    require(validate(output)==len(pages),"结构校验失败")
    return output,len(pages),rec


def cli():
    parser=argparse.ArgumentParser(description="在上理工模板中排入 JSON 内容并生成可编辑 PPTX")
    parser.add_argument("--list",action="store_true",help="列出可用模板")
    parser.add_argument("--tag",help="筛选 --list，如 红金、组会周报、光学、校园活动")
    parser.add_argument("--template",help="模板编号、中文名或英文代号")
    parser.add_argument("--template-file",help="本地空白 PPTX 路径，可省略")
    parser.add_argument("--input","-i",help="UTF-8 JSON 文件")
    parser.add_argument("--output","-o",help="导出的 PPTX 路径")
    parser.add_argument("--force",action="store_true",help="覆盖已有输出")
    parser.add_argument("--check",metavar="PPTX",help="检查已有 PPTX 的页面和引用关系")
    args=parser.parse_args()
    if args.list:
        for rec in MANIFEST["templates"]:
            if args.tag and args.tag.casefold() not in " ".join([rec["name"],rec["slug"],*rec["tags"],rec["design"]]).casefold():
                continue
            print(rec["id"],rec["name"]," / ".join(rec["tags"]),rec["file"])
        return
    if args.check:
        print("通过结构检查，共",validate(Path(args.check).read_bytes()),"页")
        return
    if not (args.input and args.output):
        parser.error("请提供 --input 内容.json --output 汇报.pptx")
    out=Path(args.output).resolve()
    require(out.suffix.lower()==".pptx","输出文件须以 .pptx 结尾")
    data=json.loads(Path(args.input).read_text(encoding="utf-8-sig"))
    require(isinstance(data,dict),"内容文件必须是 JSON 对象")
    choice=args.template or data.get("template") or MANIFEST["templates"][0]["id"]
    src=template_path(find_template(choice),args.template_file).resolve()
    require(src!=out and out!=Path(args.input).resolve(),"不能覆盖源模板")
    protected=(ROOT/"assets"/"templates",ROOT.parent/"templates",ROOT.parent/"general")
    require(not any(out.parent==d.resolve() and out.name.casefold() in
                    {r["file"].casefold() for r in MANIFEST["templates"]} for d in protected),
            "请将结果另存，保留原始模板")
    require(not out.exists() or args.force,"输出文件已存在，请换个文件名或使用 --force")
    buf,n,rec=make(data,args.template,args.template_file)
    out.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=out.parent,delete=False) as t:
        temp=Path(t.name)
        t.write(buf)
    try:
        os.replace(temp,out)
    finally:
        if temp.exists():
            temp.unlink()
    print(f"已生成 {out.name}，共 {n} 页，模板 {rec['id']} {rec['name']}")
if __name__=="__main__":
    try:
        cli()
    except (OSError,ValueError,TypeError,KeyError,AttributeError,OverflowError,E.ParseError,BadZipFile) as err:
        sys.exit("未完成生成。"+str(err))
