"""Safe helpers for PPTX revision. Run any command with -h."""

import argparse
import hashlib
import json
import os
import shutil
import subprocess
import tempfile
import zipfile
import posixpath
import re
from datetime import datetime, timezone
from pathlib import Path
from lxml import etree as ET
from PIL import Image
from pypdf import PdfReader
from project_index import digest, flat
from index_library import NS, inventory, resolve_target
from pptx_audit import audit

HERE = Path(__file__).resolve().parent


def need(test, msg):
    if not test:
        raise ValueError(msg)


def read(p):
    return json.loads(p.read_text("utf-8-sig"))


def dump(x):
    return json.dumps(x, ensure_ascii=False, sort_keys=True, indent=2)


def save(p, x):
    with p.open("x", encoding="utf8") as f:
        f.write(dump(x) + "\n")


def sig(b):
    return hashlib.sha256(b).hexdigest()


def seal(d):
    return {**d, "checksum": sig(dump(d).encode())}


def verified(path):
    d = read(path)
    need(d == seal({k: v for k, v in d.items() if k != "checksum"}), "记录校验不一致")
    return d


def xml(b):
    return ET.fromstring(b, ET.XMLParser(resolve_entities=False, no_network=True))


def page(inv, n):
    need(type(n) is int and 1 <= n <= len(inv["slides"]), "页码超出范围")
    return inv["slides"][n - 1]


def inspect(a):
    inv = inventory(a.src)
    if not a.pages:
        for s in inv["slides"]:
            print(s["page"], " ".join(s["text"])[:80])
        return
    for n in a.pages:
        s = page(inv, n)
        for x in flat(s["shapes"]):
            print(
                n,
                x["id"],
                x["kind"],
                x["name"],
                x["image_rids"],
                x["text"][:200].replace("\n", " "),
            )


def extract(a):
    inv = inventory(a.src)
    s = page(inv, a.page)
    matches = [o for o in flat(s["shapes"]) if o["id"] == a.id]
    need(len(matches) == 1, "对象不唯一")
    images = [
        r
        for r in s["relationships"]
        if r["id"] in matches[0]["image_rids"]
        and not r["external"]
        and r["type"] == "image"
        and r["target"].startswith("ppt/media/")
    ]
    need(len(images) == 1, "需要唯一内嵌图像")
    part = images[0]["target"]
    need(
        a.out.suffix.lower() == Path(part).suffix.lower()
        and a.out.suffix.lower()
        in {
            ".jpg",
            ".jpeg",
            ".png",
            ".gif",
            ".tif",
            ".tiff",
            ".emf",
            ".wmf",
            ".svg",
            ".webp",
            ".bmp",
        },
        "原图扩展名须为 " + Path(part).suffix,
    )
    with zipfile.ZipFile(a.src) as z:
        b = z.read(part)
    need(digest(a.src) == inv["source_sha256"], "源稿变化")
    with a.out.open("xb") as f:
        f.write(b)
    print(part, sig(b), a.out)


def replace(a):
    plan = read(a.plan)
    need(
        isinstance(plan, list) and plan and a.out.suffix.lower() == ".pptx",
        "需要非空 JSON 数组与新的 .pptx",
    )
    inv = inventory(a.src)
    changes = {}
    seen = set()
    with zipfile.ZipFile(a.src) as z:
        need(
            len(z.namelist()) == len(set(z.namelist()))
            and not any(k.startswith("_xmlsignatures/") for k in z.namelist()),
            "重复或签名包，停止",
        )
        for t in plan:
            part = page(inv, t["page"])["slide_part"]
            key = (part, str(t["id"]))
            old, new = t["old"], t["new"]
            need(
                key not in seen
                and isinstance(new, str)
                and isinstance(old, str)
                and old
                and new.strip()
                and old != new
                and not re.search(r"[\r\n\t]", new),
                "每个对象每批一次非空单行替换",
            )
            seen.add(key)
            if part not in changes:
                changes[part] = xml(z.read(part))
            roots = changes[part].xpath(
                ".//p:sp[p:nvSpPr/p:cNvPr/@id=$key]", namespaces=NS, key=key[1]
            )
            need(len(roots) == 1, "只支持唯一原生文本形状")
            runs = roots[0].findall("p:txBody/a:p/a:r/a:t", NS)
            need(
                sum((r.text or "").count(old) for r in runs) == 1
                and "".join(r.text or "" for r in runs).count(old) == 1,
                "原文缺失、重复或跨格式，停止",
            )
            r = next(x for x in runs if old in (x.text or ""))
            r.text = r.text.replace(old, new)
        with tempfile.TemporaryDirectory(dir=a.out.parent) as temp:
            f = Path(temp) / a.out.name
            with zipfile.ZipFile(f, "x") as out:
                for name in z.namelist():
                    b = (
                        ET.tostring(
                            changes[name],
                            encoding="UTF-8",
                            xml_declaration=True,
                            standalone=True,
                        )
                        if name in changes
                        else z.read(name)
                    )
                    out.writestr(z.getinfo(name), b)
            need(
                len(inventory(f)["slides"]) == len(inv["slides"])
                and digest(a.src) == inv["source_sha256"],
                "源稿变化或写入失败",
            )
            os.link(f, a.out)
    print(a.out, sorted(changes))


def deps(src):
    inv = inventory(src)
    with zipfile.ZipFile(src) as z:
        names = set(z.namelist())
        need(len(names) == len(z.namelist()), "重复包条目")
        cache = {}

        def fp(name):
            if name not in cache:
                cache[name] = sig(z.read(name))
            return cache[name]

        def walk(start):
            todo = [start]
            seen = {}
            while todo:
                part = todo.pop()
                if part in seen:
                    continue
                seen[part] = fp(part)
                rel = posixpath.join(
                    posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
                )
                if rel not in names:
                    continue
                seen[rel] = fp(rel)
                for r in xml(z.read(rel)):
                    if r.get("TargetMode") == "External" or r.get("Type", "").endswith(
                        "/slide"
                    ):
                        continue
                    target = resolve_target(part, r.get("Target"))
                    if target in names:
                        todo.append(target)
                    else:
                        seen[target] = "unresolved"
            return sig(dump(seen).encode())

        global_parts = {
            k: fp(k)
            for k in names
            if k.startswith(
                (
                    "ppt/slideMasters/",
                    "ppt/theme/",
                    "ppt/slideLayouts/",
                    "ppt/fonts/",
                    "ppt/notesMasters/",
                    "ppt/handoutMasters/",
                )
            )
            or k
            in (
                "ppt/presentation.xml",
                "ppt/_rels/presentation.xml.rels",
                "ppt/presProps.xml",
                "ppt/tableStyles.xml",
            )
        }
        pages = []
        for s in inv["slides"]:
            node = xml(z.read(s["slide_part"]))
            need(
                node.get("show") not in ("0", "false"),
                "存在隐藏页，需另行映射实际导出页，全检",
            )
            pages.append(
                dict(
                    id=s["slide_id"], part=s["slide_part"], source=walk(s["slide_part"])
                )
            )
    need(pages and digest(src) == inv["source_sha256"], "空稿或源稿已变化")
    return dict(
        pptx=inv["source_sha256"], shared=sig(dump(global_parts).encode()), pages=pages
    )


def pixel(p):
    with Image.open(p) as im:
        return sig(str(im.size).encode() + im.convert("RGB").tobytes())


def raster(tool, pdf, folder):
    subprocess.run(
        [tool, "-png", "-r", "120", pdf, folder / "page"], check=True, timeout=300
    )


def snapshot(src, pdf, engine, tool, folder):
    d = deps(src)
    n = len(d["pages"])
    need(len(PdfReader(pdf).pages) == n, "PDF 页数不符，不能继承")
    png = list(folder.glob("page-*.png"))
    need(len(png) == n, "图片数不符")
    for i, s in enumerate(d["pages"], 1):
        p = folder / f"page-{i:0{len(str(n))}d}.png"
        s.update(pixel=pixel(p), png=digest(p), name=p.name)
    return dict(
        **d, pdf=digest(pdf), engine=engine, tool=digest(tool), dpi=120, schema=1
    )


def decide(d, b, targets, final=False):
    allpages = set(range(1, len(d["pages"]) + 1))
    need(set(targets) <= allpages and (targets or final), "指定目标页或 --final")
    reason = ""
    if final:
        reason = "定稿或全局改动"
    elif not b:
        reason = "无有效基线"
    elif any(b[k] != d[k] for k in ["schema", "engine", "tool", "dpi", "shared"]):
        reason = "共享配置或引擎变更"
    elif [(p["id"], p["part"]) for p in d["pages"]] != [
        (p["id"], p["part"]) for p in b["pages"]
    ]:
        reason = "页序或页数变化"
    delta = (
        allpages
        if reason
        else {
            i
            for i, (x, y) in enumerate(zip(d["pages"], b["pages"]), 1)
            if x["source"] != y["source"] or x["pixel"] != y["pixel"]
        }
    )
    core = set(targets) | delta
    required = {i + j for i in core for j in (-1, 0, 1)} & allpages
    return dict(
        reason=reason or "增量",
        changed=sorted(delta) if not reason else None,
        required=sorted(required),
        reuse=sorted(allpages - required),
    )


def toolpath(arg):
    if arg:
        return arg.resolve(strict=True)
    configured = os.environ.get("POPPLER_PDFTOPPM")
    candidate = configured or shutil.which("pdftoppm")
    if candidate:
        return Path(candidate).resolve(strict=True)
    raise FileNotFoundError(
        "Set POPPLER_PDFTOPPM or pass --tool with the full path to pdftoppm."
    )


def baseline(path):
    if not path:
        return None
    try:
        b = verified(path)
        need(
            b["type"] == "visual-v1" and b["note"].strip() and b["snapshot"]["pages"],
            "验收证据不足",
        )
        n = len(b["snapshot"]["pages"])
        need(
            sorted(b["seen"] + b["reuse"]) == list(range(1, n + 1))
            and b["seen"]
            and (not b["reuse"] or b["parent"]),
            "缺页或缺上轮凭证",
        )
        return b
    except (OSError, ValueError, KeyError, TypeError, AttributeError) as e:
        print("基线不可用，恢复全检", e)
        return None


def preview(a):
    a.folder.mkdir(parents=True, exist_ok=False)
    tool = toolpath(a.tool)
    f = a.folder / "deck.pptx"
    shutil.copyfile(a.src, f)
    original = digest(f)
    need(original == digest(a.src), "源文件变化")
    if not a.final:
        need(a.pages, "指定 --pages 或 --final")
    subprocess.run(
        [
            "pwsh",
            "-NoProfile",
            "-File",
            HERE / "render_deck.ps1",
            "-Pptx",
            f.resolve(),
            "-OutDir",
            (a.folder / "render").resolve(),
            "-Engine",
            a.engine,
            "-Pdftoppm",
            tool,
            "-Dpi",
            "120",
        ],
        check=True,
        timeout=300,
    )
    for png in (a.folder / "render").glob("deck-page-*.png"):
        png.rename(a.folder / png.name[5:])
    pdf = a.folder / "deck.pdf"
    (a.folder / "render" / "deck.pdf").rename(pdf)
    d = snapshot(f, pdf, a.engine, tool, a.folder)
    need(d["pptx"] == digest(a.src) == original, "稿件在导出过程中有变化")
    b = baseline(a.baseline)
    try:
        plan = decide(d, b["snapshot"] if b else None, a.pages or [], a.final)
    except (KeyError, TypeError, IndexError):
        plan = decide(d, None, a.pages or [], a.final)
    findings = audit(f)
    save(a.folder / "audit.json", findings)
    save(
        a.folder / "plan.json",
        seal(
            dict(
                snapshot=d,
                plan=plan,
                source=os.path.relpath(a.src.resolve(), a.folder.resolve())
                if a.src.resolve().drive == a.folder.resolve().drive
                else str(a.src.resolve()),
                audit=digest(a.folder / "audit.json"),
                parent=b["checksum"] if plan["reuse"] else None,
            )
        ),
    )
    print(plan["reason"], "读图", plan["required"], "沿用", len(plan["reuse"]), "页")
    print(
        "审核提示总数",
        len(findings),
        "待读页提示",
        sum(t["slide"] in plan["required"] for t in findings),
    )
    for i in plan["required"]:
        print(a.folder / d["pages"][i - 1]["name"])


def checked(folder):
    p = verified(folder / "plan.json")
    s = p["snapshot"]
    need(
        digest(folder / "deck.pptx") == s["pptx"] == digest(folder / p["source"])
        and digest(folder / "deck.pdf") == s["pdf"]
        and digest(folder / "audit.json") == p["audit"],
        "源稿、导出件或审计变化，请重新导出",
    )
    for x in s["pages"]:
        need(digest(folder / x["name"]) == x["png"], "图片变化，请重验")
    return p


def receipt(s, seen, reuse, note, parent):
    need(bool(note.strip()), "填写读图证据")
    return seal(
        dict(
            type="visual-v1",
            snapshot=s,
            seen=seen,
            reuse=reuse,
            note=note,
            parent=parent,
            time=datetime.now(timezone.utc).isoformat(),
        )
    )


def confirm(a):
    p = checked(a.folder)
    plan = p["plan"]
    need(
        sorted(a.seen) == plan["required"], "请按计划逐页打开，填写实际完成的全部待读页"
    )
    save(
        a.folder / "visual.json",
        receipt(p["snapshot"], plan["required"], plan["reuse"], a.note, p["parent"]),
    )
    print("已记录视觉检查，静态问题另计", a.folder / "visual.json")


def deliver(a):
    p = checked(a.folder)
    v = baseline(a.folder / "visual.json")
    need(
        v
        and v["snapshot"] == p["snapshot"]
        and v["seen"] == p["plan"]["required"]
        and v["parent"] == p["parent"],
        "缺少本版读图记录",
    )
    issues = read(a.folder / "audit.json")
    n = sum(t["severity"] == "error" for t in issues)
    need(
        not issues or (a.audit_note and a.audit_note.strip()),
        "审计有提示，需核对并明确历史问题、处理结果和获准例外",
    )
    need(
        not a.out.exists() and a.out.parent.is_dir(), "仅写入现有父目录下的新版本子目录"
    )
    with tempfile.TemporaryDirectory(dir=a.out.parent) as tmp:
        d = Path(tmp) / "bundle"
        d.mkdir()
        for name in ["deck.pptx", "deck.pdf", "audit.json", "visual.json", "plan.json"]:
            shutil.copyfile(a.folder / name, d / name)
        need(
            checked(a.folder) == p
            and all(
                digest(d / x.name) == digest(x)
                for x in a.folder.iterdir()
                if (d / x.name).is_file()
            ),
            "交付文件校验失败",
        )
        (d / "handoff.md").write_text(
            f"# {a.out.name}\n\n源稿 {Path(p['source']).name}\n\n引擎 {v['snapshot']['engine']}。本轮读图 {v['seen']}。沿用 {v['reuse']}。\n\n{v['note']}\n\n静态检查 {n} 个错误，{len(issues)-n} 个提示。{a.audit_note or ''}\n\n视觉回执 visual.json。",
            encoding="utf8",
        )
        d.rename(a.out)
    print(a.out, "静态错误数", n)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(required=True)
    for fn in (inspect, extract, replace, preview, confirm, deliver):
        cmd = sub.add_parser(fn.__name__)
        cmd.set_defaults(func=fn)
        if fn in (inspect, extract, replace, preview):
            cmd.add_argument("src", type=Path)
        if fn in (preview, confirm, deliver):
            cmd.add_argument("folder", type=Path)
        if fn in (inspect, preview):
            cmd.add_argument("--pages", nargs="+", type=int)
        if fn in (extract, replace, deliver):
            cmd.add_argument("out", type=Path)
        if fn == extract:
            cmd.add_argument("--page", type=int, required=True)
            cmd.add_argument("--id", required=True)
        if fn == replace:
            cmd.add_argument("--plan", type=Path, required=True)
        if fn == preview:
            cmd.add_argument(
                "--engine", choices=["wps", "powerpoint", "soffice"], required=True
            )
            cmd.add_argument("--tool", type=Path)
            cmd.add_argument("--baseline", type=Path)
            cmd.add_argument("--final", action="store_true")
        if fn == confirm:
            cmd.add_argument("--seen", nargs="+", type=int, required=True)
            cmd.add_argument("--note", required=True)
        if fn == deliver:
            cmd.add_argument("--audit-note")
    a = p.parse_args()
    a.func(a)


if __name__ == "__main__":
    main()
