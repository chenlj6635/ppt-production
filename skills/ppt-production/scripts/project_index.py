"""Local project slide and image catalogue. No uploads or external link resolution."""

import argparse
import base64
import io
import json
import os
import re
import tempfile
import zipfile
from pathlib import Path
from hashlib import sha256
from PIL import Image, ImageOps
from index_library import inventory, ET, NS

SKIP = {
    "tmp",
    "temp",
    "private",
    "local",
    "node_modules",
    "backup",
    "backups",
    "素材库索引",
    "项目素材索引",
    "__pycache__",
}


def digest(f):
    h = sha256()
    with f.open("rb") as stream:
        for block in iter(lambda: stream.read(1048576), b""):
            h.update(block)
    return h.hexdigest()


def flat(shapes):
    for s in shapes:
        if s["kind"] == "grpSp":
            yield from flat(s["children"])
        else:
            yield s


def thumbnail(raw):
    try:
        with Image.open(io.BytesIO(raw)) as im:
            if (
                im.format not in {"PNG", "JPEG", "WEBP", "BMP", "GIF", "TIFF"}
                or im.width * im.height > 42000000
            ):
                return None
            im.thumbnail((156, 96))
            pic = ImageOps.exif_transpose(im).convert("RGBA")
            bg = Image.new("RGB", pic.size, "white")
            bg.paste(pic, mask=pic.getchannel("A"))
            buf = io.BytesIO()
            bg.save(buf, "JPEG", quality=76)
            return base64.b64encode(buf.getvalue()).decode()
    except (OSError, ValueError, Image.DecompressionBombError):
        return None


def scan(f, thumbs):
    data = inventory(f)
    pages = []
    cache = {}
    with zipfile.ZipFile(f) as z:
        for s in data["slides"]:
            rel = {r["id"]: r for r in s["relationships"] if not r["external"]}
            root = ET.fromstring(z.read(s["slide_part"]))
            text = " ".join(
                " ".join(q["text"].split()) for q in flat(s["shapes"]) if q["text"]
            )
            notes = ""
            for r in rel.values():
                if r["type"] == "notesSlide":
                    n = ET.fromstring(z.read(r["target"]))
                    notes += " " + " ".join(
                        x.text or "" for x in n.findall(".//a:t", NS)
                    )
            dois = sorted(
                set(
                    x.rstrip(".,;)")
                    for x in re.findall(
                        r"10\.\d{4,9}/[-._;()/:a-zA-Z0-9]+", text + " " + notes, re.I
                    )
                )
            )
            images = []
            for obj in flat(s["shapes"]):
                for rid in obj["image_rids"]:
                    r = rel.get(rid)
                    if not r or r["type"] != "image":
                        continue
                    part = r["target"]
                    if part not in cache:
                        b = z.read(part)
                        h = sha256(b).hexdigest()
                        if h not in thumbs:
                            thumbs[h] = thumbnail(b)
                        cache[part] = h
                    images.append(dict(id=obj["id"], part=part, hash=cache[part]))
            pages.append(
                dict(
                    page=s["page"],
                    xml=s["slide_xml_sha256"],
                    text=text,
                    doi=dois,
                    images=images,
                    hidden=root.get("show") in ("0", "false"),
                    charts=sum(r["type"] == "chart" for r in rel.values()),
                    tables=len(root.findall(".//a:tbl", NS)),
                )
            )
    return dict(hash=data["source_sha256"], pages=pages)


def put(path, text):
    with tempfile.NamedTemporaryFile(
        dir=path.parent, mode="w", encoding="utf8", delete=False
    ) as t:
        t.write(text)
    os.replace(t.name, path)


def rows(db):
    return [(f, s) for f, d in db["files"].items() for s in d["pages"]]


def build(root, out):
    out.mkdir(parents=True, exist_ok=True)
    dest = out / "catalog.json"
    old = json.loads(dest.read_text("utf8")) if dest.exists() else {}
    if old and old.get("type") != "project-slides-1":
        raise ValueError("非项目索引目录")
    thumbs = old.get("thumbs", {})
    files = {}
    reused = 0
    for folder, dirs, names in os.walk(root):
        dirs[:] = sorted(
            d
            for d in dirs
            if not d.startswith(".")
            and d.casefold() not in SKIP
            and (Path(folder) / d).resolve() != out.resolve()
            and (Path(folder) / d).resolve().is_relative_to(root)
        )
        for n in sorted(names):
            f = Path(folder) / n
            if (
                n.startswith(("~", "."))
                or "备份" in n
                or ".before-edit-" in n
                or "backup" in n.casefold()
                or f.suffix.lower() != ".pptx"
                or not f.resolve().is_relative_to(root)
            ):
                continue
            key = f.relative_to(root).as_posix()
            prev = old.get("files", {}).get(key)
            if prev and digest(f) == prev["hash"]:
                files[key] = prev
                reused += 1
            else:
                item = scan(f, thumbs)
                if digest(f) != item["hash"]:
                    raise ValueError("源稿保存中，请稍后刷新 " + key)
                files[key] = item
    db = dict(type="project-slides-1", files=files)
    slides = rows(db)
    refs = {}
    for f, s in slides:
        for im in s["images"]:
            refs.setdefault(im["hash"], []).append([f, s["page"], im["id"]])
    db.update(refs=refs, thumbs={k: thumbs[k] for k in refs})
    desc = f'{len(files)} 份 PPTX，{len(slides)} 页，{sum(map(len,refs.values()))} 处图片引用，{len(refs)} 份去重图片，{sum(bool(x) for x in db["thumbs"].values())} 份有缩略图'
    from urllib.parse import quote

    def link_target(name):
        source = root / name
        try:
            path = Path(os.path.relpath(source, out)).as_posix()
        except ValueError:  # A different drive cannot have a relative link.
            return None
        return quote(path)

    db["links"] = {name: link_target(name) for name in files}
    md = [
        "# 项目素材索引",
        "",
        desc,
        "",
        "[检索图文与来源](项目素材检索.html)",
        "",
        "图像是嵌入原图的缩略图，可能含被裁掉的内容。页文取自文本对象，仅提取备注中的 DOI。相同二进制图像合并来源。隐藏页另标。旧稿只作候选，复用时核对原页、论文与使用限制。索引含本地资料，仅限项目内部使用。",
        "",
        "使用 ppt-production 的 scripts/project_index.py build . 在项目根刷新。按文件内容指纹复用，已移除的稿件不再收录。跳过临时目录、备份目录及 private、local 目录。",
        "",
    ]
    for f, d in files.items():
        link = db["links"][f]
        title = Path(f).stem.replace("[", "［").replace("]", "］").replace("<", "＜")
        md.extend([f"## [{title}]({link})" if link else f"## {title}", ""])
        for s in d["pages"]:
            md.append(
                f"- P{s['page']} {'[隐藏]' if s['hidden'] else ''} 图{len(s['images'])} 表{ s['tables']} 图表{s['charts']}  "
                + s["text"][:85].replace("<", "＜").replace("[", "［")
                + " "
                + " ".join(s["doi"][:3])
            )
        md.append("")
    encoded = json.dumps(db, ensure_ascii=False, separators=(",", ":"))
    put(
        out / "项目素材检索.html",
        HTML.replace("DATA_HERE", encoded.replace("<", r"\u003c")).replace(
            "STATS_HERE", desc, 1
        ),
    )
    put(out / "项目素材索引.md", "\n".join(md))
    put(dest, encoded)
    print(desc, "复用", reused)


HTML = r"""<!doctype html><html lang="zh"><meta charset="utf-8"><meta name="referrer" content="no-referrer">
<title>项目素材检索</title><style>body{font:16px/1.55 system-ui;max-width:1120px;margin:auto;color:#202437;padding:0 18px}
header{background:white;position:sticky;top:0;border-bottom:2px solid #540054;padding:12px 0}input[type=search]{padding:9px;width:50%}
article{border-bottom:1px solid #ccc;padding:18px 0}a,b{color:#540054}button{cursor:pointer;padding:6px;margin:3px;background:white;border:1px solid #aaa}img{display:block;margin:auto}p{margin:6px 0;overflow-wrap:anywhere}small{color:#576173}</style>
<header><b>研究素材　</b>STATS_HERE<p>
<input id="q" type="search" placeholder="输入课题、文件名、DOI 或图片指纹，空格表示同时匹配"> <label><input id="pics" type="checkbox">仅含图</label>
<button id="clear">重置</button> <span id="count"></span></p><small>点击缩略图查看同图出处。显示原图缩略图，未按页面裁剪。旧稿内容及引用须回查，仅限内部使用。</small></header>
<main></main><button id="more">再看 30 页</button>
<script>
const db=DATA_HERE, el=id=>document.getElementById(id), main=document.querySelector('main'), rows=[];
for(const [f,d] of Object.entries(db.files))for(const s of d.pages)rows.push([f,s,[f,s.text,...s.doi,...s.images.map(x=>x.hash)].join(' ').toLowerCase()]);
let found=[],start=0;
function add(p,t,v){let e=document.createElement(t);e.textContent=v;p.append(e);return e}
function next(){
for(const [f,s] of found.slice(start,start+30)){
let a=add(main,'article',''),link=add(a,'a',f);if(db.links[f])link.href=db.links[f];
add(a,'b','　P'+s.page+(s.hidden?' 隐藏':'')+'　图 '+s.images.length+'　表 '+s.tables+'　图表 '+s.charts);
add(a,'p',s.text.slice(0,270));if(s.doi.length)add(a,'p',s.doi.join('　'));
for(const x of s.images){let t=db.thumbs[x.hash],b=add(a,'button','对象 '+x.id+' · '+db.refs[x.hash].length+' 处');b.title=x.part+' '+x.hash;if(t)add(b,'img','').src='data:image/jpeg;base64,'+t;b.onclick=()=>{el('q').value=x.hash;search()}}
}start+=30;el('more').hidden=start>=found.length}
function search(){let keys=el('q').value.trim().toLowerCase().split(/\s+/);found=rows.filter(([f,s,t])=>(!el('pics').checked||s.images.length)&&keys.every(k=>t.includes(k)));start=0;main.replaceChildren();el('count').textContent=found.length+' 页';window.scrollTo(0,0);next()}
el('q').oninput=el('pics').onchange=search;el('more').onclick=next;el('clear').onclick=()=>{el('q').value='';el('pics').checked=false;search()};search()
</script></html>"""

if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("action", choices=["build", "find"])
    p.add_argument("root", type=Path)
    p.add_argument("words", nargs="*")
    p.add_argument("--out", type=Path)
    p.add_argument("--limit", type=int, default=12)
    a = p.parse_args()
    root = a.root.resolve()
    if not root.is_dir():
        p.error("项目目录不存在")
    out = a.out or root / "PPT/项目素材索引"
    if a.action == "build":
        build(root, out)
    else:
        db = json.loads((out / "catalog.json").read_text("utf8"))
        checked = {}
        for f, s in rows(db):
            hay = " ".join(
                [f, s["text"], *s["doi"], *(x["hash"] for x in s["images"])]
            ).casefold()
            if not all(w.casefold() in hay for w in a.words):
                continue
            path = (root / f).resolve()
            if f not in checked:
                checked[f] = (
                    path.is_relative_to(root)
                    and path.is_file()
                    and digest(path) == db["files"][f]["hash"]
                )
            if not checked[f]:
                print("索引已过期，跳过", f)
                continue
            print(
                f,
                s["page"],
                "隐藏" if s["hidden"] else "",
                s["text"][:100],
                s["doi"][:4],
                "图ID",
                [x["id"] for x in s["images"]],
            )
            a.limit -= 1
            if a.limit <= 0:
                break
