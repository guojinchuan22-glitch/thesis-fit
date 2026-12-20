"""ThesisFit — local, paragraph-scoped DOCX formatting. Python 3.10+, lxml."""

import argparse
import json
import re
import sys
from collections import Counter, defaultdict
from copy import deepcopy
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile, ZipInfo

from lxml import etree as X

VERSION = "0.1.0"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MAIN = "word/document.xml"
STYLES = "word/styles.xml"
LABEL = {
    "body": "正文",
    "title": "篇名",
    "h1": "一级标题",
    "h2": "二级标题",
    "h3": "三级标题",
    "h4": "四级标题",
    "abstract": "摘要",
    "keywords": "关键词",
    "caption": "图表题注",
    "references": "文献条目",
    "byline": "作者",
    "ref_title": "文献标题",
    "skip": "保留原样",
}
P_ORDER = [
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
]
R_ORDER = [
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
    "rPrChange",
]
P_FIELDS = {
    "jc": "val",
    "spacing": "line lineRule before after beforeLines afterLines beforeAutospacing afterAutospacing",
    "ind": "left right start end firstLine hanging firstLineChars hangingChars leftChars rightChars",
}
R_FIELDS = {"rFonts": "ascii eastAsia hAnsi cs", "sz": "val", "szCs": "val", "b": "val"}
GLOSS = {
    "jc": "对齐",
    "spacing": "段距和行距",
    "ind": "缩进",
    "rFonts": "字体",
    "sz": "字号",
    "szCs": "复杂文字字号",
    "b": "字重",
    "color": "颜色",
}
NAMES = {
    "normal": "body",
    "正文": "body",
    "bodytext": "body",
    "正文文本": "body",
    "普通": "body",
    "标题": "title",
    "title": "title",
    "论文题目": "title",
    "篇名": "title",
    "题名": "title",
    "articletitle": "title",
    "摘要": "abstract",
    "abstract": "abstract",
    "摘要正文": "abstract",
    "关键词": "keywords",
    "keywords": "keywords",
    "caption": "caption",
    "题注": "caption",
    "图题": "caption",
    "表题": "caption",
    "文献条目": "references",
    "文献标题": "ref_title",
    "参考文献标题": "ref_title",
    "bibliography": "references",
    "参考文献正文": "references",
    "author": "byline",
    "作者": "byline",
}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def attr(node, key="val", default=""):
    return node.get(W + key, default) if node is not None else default


def text(p):
    return "".join(t.text or "" for t in p.iter(W + "t"))


def digest(data):
    return sha256(data).hexdigest()


def xml(data):
    root = X.fromstring(
        data, X.XMLParser(no_network=True, resolve_entities=False, load_dtd=False)
    )
    require(not root.getroottree().docinfo.doctype, "含 DTD，停止处理。")
    return root


def read_doc(path):
    path = Path(path)
    require(path.suffix.lower() == ".docx", "请先转换为未加密的 DOCX。")
    require(path.stat().st_size <= 128 * 1024**2, "文档超过 128 MiB，请先缩减图片。")
    with ZipFile(path) as z:
        members = z.infolist()
        require(
            len(members) <= 5000 and sum(m.file_size for m in members) <= 256 * 1024**2,
            "展开后的文件过大。",
        )
        require(len(set(z.namelist())) == len(members), "文档中存在重名部件。")
        require(
            not any(
                "_xmlsignatures/" in m.filename.lower()
                or "vbaproject" in m.filename.lower()
                for m in members
            ),
            "含数字签名或宏，停止处理。",
        )
        data = {m.filename: z.read(m) for m in members}
    require(
        MAIN in data and STYLES in data and "[Content_Types].xml" in data,
        "缺少正文或样式部件。",
    )
    require(b"macroEnabled" not in data["[Content_Types].xml"], "不处理含宏的文件。")
    return data


def ensure(parent, name, order):
    node = parent.find(W + name)
    if node is None:
        rank = order.index(name)
        pos = next(
            (
                i
                for i, e in enumerate(parent)
                if isinstance(e.tag, str)
                and e.tag.startswith(W)
                and e.tag[len(W) :] in order[rank + 1 :]
            ),
            len(parent),
        )
        node = X.Element(W + name)
        parent.insert(pos, node)
    return node


def prop(parent, group):
    node = parent.find(W + group)
    if node is None:
        node = X.Element(W + group)
        parent.insert(0, node)
    return node


def fields(node, spec):
    if node is None:
        return {}
    out = {}
    for key, keys in spec.items():
        e = node.find(W + key)
        if e is None:
            continue
        data = {a: attr(e, a) for a in keys.split() if attr(e, a)}
        if key == "rFonts":
            # Word 主题字体跟随原文主题，不能直接跨文件解释。
            for a in ("ascii", "hAnsi", "eastAsia", "cs"):
                if attr(e, a + "Theme") or (a == "cs" and attr(e, "cstheme")):
                    data.pop(a, None)
        if key == "b":
            data = {
                "val": "0"
                if data.get("val", "1").lower() in ("0", "off", "false")
                else "1"
            }
        if data:
            out[key] = data
    return out


def overlay(base, patch):
    out = dict(base)
    for k, v in patch.items():
        if k in ("spacing", "rFonts", "ind"):
            prev = dict(out.get(k, {}))
            if k == "ind" and any(
                a in v
                for a in ("firstLine", "firstLineChars", "hanging", "hangingChars")
            ):
                for a in ("firstLine", "firstLineChars", "hanging", "hangingChars"):
                    prev.pop(a, None)
            v = {**prev, **v}
        out[k] = v
    return out


def common_run(p):
    rows = [
        fields(r.find(W + "rPr"), R_FIELDS)
        for r in p.findall(W + "r")
        if text(r).strip()
        and r.find(W + "rPr/" + W + "vertAlign") is None
        and r.find(W + "rPr/" + W + "rStyle") is None
    ]
    if not rows:
        return {}
    return {
        k: v for k, v in rows[0].items() if all(row.get(k) == v for row in rows[1:])
    }


def role(name, level):
    key = re.sub(r"[\s_\-]", "", name).lower()
    h = re.fullmatch(r"(?:heading|标题|章标题|节标题)([1-4])", key)
    if h:
        return "h" + h[1]
    if key in NAMES and NAMES[key] != "body":
        return NAMES[key]
    if level in ("0", "1", "2", "3"):
        return "h" + str(int(level) + 1)
    return NAMES.get(key, "skip")


class Document:
    def __init__(self, data):
        self.root = xml(data[MAIN])
        self.body = self.root.find(W + "body")
        require(self.body is not None, "请用 Word 或 WPS 另存为常规 DOCX。")
        self.paras = self.body.findall(W + "p")
        self.sections = self.body.findall(
            W + "p/" + W + "pPr/" + W + "sectPr"
        ) + self.body.findall(W + "sectPr")
        self.styles = {}
        self.default = "Normal"
        self.cache = {}
        root = xml(data[STYLES])
        for st in root.findall(W + "style"):
            if attr(st, "type") == "paragraph":
                self.styles[attr(st, "styleId")] = st
                if attr(st, "default") in ("1", "true", "on"):
                    self.default = attr(st, "styleId")
        self.defaults = {}
        for group, spec in [("pPr", P_FIELDS), ("rPr", R_FIELDS)]:
            self.defaults.update(
                fields(
                    root.find(W + "docDefaults/" + W + group + "Default/" + W + group),
                    spec,
                )
            )

    def info(self, p):
        sid = attr(p.find(W + "pPr/" + W + "pStyle")) or self.default
        if sid not in self.cache:
            chain = []
            key = sid
            seen = set()
            while key in self.styles:
                require(key not in seen, "样式循环继承，请先修复样式。")
                seen.add(key)
                st = self.styles[key]
                chain.append(st)
                key = attr(st.find(W + "basedOn"))
            name = attr(chain[0].find(W + "name")) if chain else sid
            fmt = dict(self.defaults)
            level = ""
            for st in reversed(chain):
                fmt = overlay(fmt, fields(st.find(W + "pPr"), P_FIELDS))
                fmt = overlay(fmt, fields(st.find(W + "rPr"), R_FIELDS))
                level = attr(st.find(W + "pPr/" + W + "outlineLvl")) or level
            self.cache[sid] = (name, level, fmt)
        name, level, fmt = self.cache[sid]
        level = attr(p.find(W + "pPr/" + W + "outlineLvl")) or level
        fmt = overlay(fmt, fields(p.find(W + "pPr"), P_FIELDS))
        return role(name, level), overlay(fmt, common_run(p)), name


def profile(template, mapping):
    pool = defaultdict(list)
    for i, p in enumerate(template.paras, 1):
        if not text(p).strip():
            continue
        r, fmt, name = template.info(p)
        r = mapping.get(str(i), r)
        if r in ("h1", "h2", "h3", "h4", "title") and "b" not in fmt:
            fmt = {**fmt, "b": {"val": "0"}}
        if r != "skip":
            pool[r].append((i, fmt, name))
    plans = {}
    warnings = []
    for k, items in pool.items():
        forced = [item for item in items if str(item[0]) in mapping]
        choices = forced or items
        f = Counter(json.dumps(it[1], sort_keys=True) for it in choices)
        best, n = f.most_common(1)[0]
        if n * 2 <= len(choices):
            warnings.append(LABEL[k] + "有多种版式，未选出多数样例。请指定模板段号。")
            continue
        hit = next(it for it in choices if json.dumps(it[1], sort_keys=True) == best)
        if hit[1]:
            plans[k] = hit
        if len(f) > 1:
            warnings.append(f"{LABEL[k]}有多种版式，采用模板第 {hit[0]} 段的多数格式。")
    return plans, warnings


def render_value(key, data):
    val = data.get("val", "")
    if key == "jc":
        return {
            "left": "靠左",
            "center": "居中",
            "right": "靠右",
            "both": "两端对齐",
            "distribute": "分散对齐",
        }.get(val, val)
    if key == "b":
        return "加粗" if val == "1" else "常规"
    if key in ("sz", "szCs") and val.isdigit():
        return f"{int(val) / 2:g} 磅"
    if key == "rFonts":
        return " / ".join(
            dict.fromkeys(
                data[k] for k in ("eastAsia", "ascii", "hAnsi", "cs") if data.get(k)
            )
        )
    if key == "ind":
        if "firstLineChars" in data:
            return f"首行 {int(data['firstLineChars']) / 100:g} 字"
        if "firstLine" in data:
            return f"首行 {int(data['firstLine']) / 20:g} 磅"
    if key == "spacing" and data.get("line"):
        unit = 240 if data.get("lineRule", "auto") == "auto" else 20
        return f"行距 {int(data['line']) / unit:g} " + ("倍" if unit == 240 else "磅")
    return " ".join(f"{a}={b}" for a, b in data.items()) or "继承"


def delta(before, after):
    notes = []
    for k, vals in after.items():
        prev = {a: b for a, b in before.get(k, {}).items() if a in vals}
        if k == "szCs" and after.get("sz") == vals and before.get("sz") == prev:
            continue
        if k == "spacing":
            for prop, lab in [("before", "段前"), ("after", "段后")]:
                a, b = prev.get(prop), vals.get(prop)
                if a != b and b is not None:
                    start = f"{int(a) / 20:g} 磅" if a is not None else "继承"
                    notes.append(f"{lab}　{start} → {int(b) / 20:g} 磅")
            prev = {a: v for a, v in prev.items() if a not in ("before", "after")}
            vals = {a: v for a, v in vals.items() if a not in ("before", "after")}
        if prev == vals:
            continue
        x, y = render_value(k, prev), render_value(k, vals)
        if x == y:
            x, y = [
                " ".join(f"{a}={b}" for a, b in v.items()) or "继承"
                for v in (prev, vals)
            ]
        notes.append(GLOSS[k] + "　" + (x or "继承") + " → " + y)
    return notes


def write_value(node, k, vals):
    order = P_ORDER if k in P_FIELDS else R_ORDER
    e = ensure(node, k, order)
    if k in ("ind", "spacing"):
        # Keep unrelated direct settings. Remove contradictory units or hanging/first-line attributes.
        groups = (
            (
                ("firstLine", "firstLineChars", "hanging", "hangingChars"),
                ("left", "start", "leftChars"),
                ("right", "end", "rightChars"),
            )
            if k == "ind"
            else (
                ("before", "beforeLines", "beforeAutospacing"),
                ("after", "afterLines", "afterAutospacing"),
            )
        )
        for group in groups:
            if any(name in vals for name in group):
                for name in group:
                    e.attrib.pop(W + name, None)
    for key, value in vals.items():
        if k == "rFonts":
            e.attrib.pop(W + (key + "Theme" if key != "cs" else "cstheme"), None)
        e.set(W + key, value)


def protected_run(r):
    return any(
        r.find(W + "rPr/" + W + k) is not None
        for k in ("rStyle", "vertAlign", "vanish", "webHidden")
    ) or any(
        e.tag not in (W + "rPr", W + "t", W + "tab", W + "br", W + "cr") for e in r
    )


def matches(actual, desired):
    """Templates specify a subset (e.g. first line, independent of inherited left indent)."""
    return all(actual.get(k) == v for k, v in desired.items())


def apply_paragraph(p, target, before, kind, clear):
    changed = []
    for k in P_FIELDS:
        if k in target and not matches(before.get(k, {}), target[k]):
            write_value(prop(p, "pPr"), k, target[k])
            changed.append(k)
    cleared = 0
    retained = 0
    for r in p.findall(W + "r"):
        if not text(r).strip() or protected_run(r):
            continue
        props = r.find(W + "rPr")
        local = fields(props, R_FIELDS)
        for k in R_FIELDS:
            if k not in target:
                continue
            if k == "b" and kind not in ("title", "h1", "h2", "h3", "h4"):
                continue
            if not matches({**before.get(k, {}), **local.get(k, {})}, target[k]):
                write_value(prop(r, "rPr"), k, target[k])
                changed.append(k)
        color = r.find(W + "rPr/" + W + "color")
        if color is not None and attr(color).upper() not in ("AUTO", "000000", ""):
            if (
                clear
                and kind == "body"
                and attr(color).upper() == clear
                and not attr(color, "themeColor")
            ):
                props.remove(color)
                cleared += 1
            else:
                retained += 1
    return changed, cleared, retained


def margins(source, template, notes):
    diffs = []
    if not source.sections or len(source.sections) != len(template.sections):
        notes.append("分节数量不同或缺少分节标记，保留所有页面设置。")
        return diffs
    for i, (a, b) in enumerate(zip(source.sections, template.sections), 1):
        old = a.find(W + "pgMar")
        new = b.find(W + "pgMar")
        if old is None or new is None:
            notes.append(f"第 {i} 节缺少页边距信息，保留原设置。")
            continue

        def page(sect):
            size = sect.find(W + "pgSz")
            return (
                attr(size, "w"),
                attr(size, "h"),
                attr(size, "orient") or "portrait",
                attr(sect.find(W + "cols"), "num") or "1",
            )

        if page(a) != page(b):
            notes.append(f"第 {i} 节的纸张、方向或栏数不同，保留原页面，请复核。")
            continue
        for k, s in zip(["left", "right", "top", "bottom"], ["左", "右", "上", "下"]):
            x, y = attr(old, k), attr(new, k)
            if x and y and x != y:
                require(abs(int(y)) < 50000, "模板页边距超出可用范围。")
                old.set(W + k, y)
                diffs.append(
                    f"第 {i} 节{s}边距　{int(x) * 25.4 / 1440:.1f} → {int(y) * 25.4 / 1440:.1f} mm"
                )
    return diffs


def project(source, template, mode, clear, mapping):
    for group, doc in [("source", source), ("template", template)]:
        sub = mapping.get(group, {})
        require(isinstance(sub, dict), "映射分组应为对象。")
        for key, val in sub.items():
            require(
                key.isdigit()
                and str(int(key)) == key
                and 0 < int(key) <= len(doc.paras)
                and val in LABEL,
                "映射中有无效段号或类别。",
            )
    plans, notes = profile(template, mapping.get("template", {}))
    rows = []
    previous = 0
    depth = 0
    have_toc = any(
        re.search(r"\bTOC\b", v, re.IGNORECASE)
        for v in [x.text or "" for x in source.root.iter(W + "instrText")]
        + [attr(x, "instr") for x in source.root.iter(W + "fldSimple")]
    )
    if mode == "thesis" and not have_toc:
        notes.append("未检出自动目录域。完整学位论文请核对目录，节选可忽略。")
    if mode == "journal":
        notes.append(
            "转投前核对作者信息、参考文献体例和匿名审稿要求。页眉页脚保留原稿。"
        )
    if source.body.find(W + "sdt") is not None:
        notes.append("发现顶层内容控件，内部段落保持原样，请核对。")
    if any("rFonts" not in entry[1] for entry in plans.values()):
        notes.append("部分字体仅由主题或软件默认值决定。请打开副本核对字体。")
    if not plans:
        notes.append("未能从模板取得可用样例，建议指定示范段落。")
    for i, p in enumerate(source.paras, 1):
        blocked = depth > 0
        for fld in p.iter(W + "fldChar"):
            if attr(fld, "fldCharType") == "begin":
                depth += 1
            if attr(fld, "fldCharType") == "end":
                depth = max(0, depth - 1)
            blocked = True
        sample = text(p).strip()
        if not sample:
            continue
        r, before, name = source.info(p)
        manual = mapping.get("source", {}).get(str(i))
        kind = manual or r
        row = {
            "n": i,
            "sample": sample[:48] + ("…" if len(sample) > 48 else ""),
            "kind": LABEL[kind],
            "style": name,
            "changes": [],
            "review": [],
            "example": None,
        }
        rows.append(row)
        msg = row["review"]
        if kind.startswith("h") and kind[1:].isdigit():
            level = int(kind[-1])
            if previous and level > previous + 1:
                msg.append(f"标题从 {previous} 级跳到 {level} 级，请确认层级。")
            label = re.match(r"^(\d+(?:\.\d+){1,3})\s+", sample)
            if label and label[1].count(".") + 1 != level:
                msg.append(
                    f"编号 {label[1]} 与现有 {level} 级样式可能不符，未自动改层级。"
                )
            previous = level
        if blocked or any(
            next(p.iter(W + t), None) is not None
            for t in (
                "fldSimple",
                "instrText",
                "drawing",
                "object",
                "pict",
                "sdt",
                "ins",
                "del",
                "moveFrom",
                "moveTo",
                "rPrChange",
                "pPrChange",
            )
        ):
            msg.append("含自动域、对象、控件或修订，整段保留。")
            continue
        if kind == "skip":
            if not manual:
                msg.append("未识别段落用途，保留原样。")
            continue
        if (
            kind == "body"
            and not manual
            and (
                re.match(
                    r"^(第[〇一二三四五六七八九十百\d]+[章节篇]|[0-9]+(?:\.\d+){1,4}\s|摘\s*要|关键词|参考文献|\[\d+\]|[图表]\s*\d|Abstract\b|Key\s*words\b|References\b)",
                    sample,
                    re.IGNORECASE,
                )
                or (len(sample) < 65 and before.get("jc", {}).get("val") == "center")
            )
        ):
            msg.append("可能是标题、题注或前置内容，请指定用途。")
            continue
        if kind not in plans:
            msg.append("模板缺少同类的明确样例，保留原样。")
            continue
        idx, target, _ = plans[kind]
        row["example"] = idx
        if any(
            v not in ("", "0") and key not in target.get("ind", {})
            for key, v in before.get("ind", {}).items()
            if key in ("left", "right", "start", "end", "leftChars", "rightChars")
        ):
            msg.append("模板未明确两侧缩进，沿用原值，请核对。")
        if p.find(W + "pPr/" + W + "numPr") is not None:
            target = {k: v for k, v in target.items() if k != "ind"}
            msg.append("保留自动编号缩进，请检查序号。")
        if manual and manual != r:
            msg.append("按指定用途套用外观，原生样式和大纲级别不变。")
        changed, cleared, retained = apply_paragraph(p, target, before, kind, clear)
        changes = row["changes"]
        changes.extend(delta(before, {k: target[k] for k in dict.fromkeys(changed)}))
        if changed and not changes:
            changes.append("统一局部字体或字号")
        if cleared:
            changes.append(f"清除 {cleared} 处手动字色 #{clear}，恢复继承颜色")
        if retained:
            shades = sorted(
                {
                    attr(c).upper()
                    for c in p.findall(W + "r/" + W + "rPr/" + W + "color")
                    if attr(c).upper() not in ("AUTO", "000000", "")
                }
            )
            msg.append(
                f"保留 {retained} 处局部字色（{'、'.join('#' + v for v in shades[:5])}），请确认用途。"
            )
        if p.find(W + "hyperlink") is not None:
            msg.append("超链接及其显示格式保留。")
    layout = margins(source, template, notes)
    return rows, notes, layout


def invariant(root):
    """Remove only editable layout properties on top-level paragraphs, never table/field content."""
    clone = deepcopy(root)
    body = clone.find(W + "body")
    for p in body.findall(W + "p"):
        for parent, tag, allowed in [(p, "pPr", P_FIELDS)] + [
            (r, "rPr", set(R_FIELDS) | {"color"})
            for r in p.findall(W + "r")
            if not protected_run(r)
        ]:
            pr = parent.find(W + tag)
            if pr is None:
                continue
            for child in list(pr):
                if child.tag in {W + x for x in allowed}:
                    pr.remove(child)
            if not len(pr) and not pr.attrib and not (pr.text or "").strip():
                parent.remove(pr)
    for m in body.findall(W + "sectPr/" + W + "pgMar") + body.findall(
        W + "p/" + W + "pPr/" + W + "sectPr/" + W + "pgMar"
    ):
        for k in ("left", "right", "top", "bottom"):
            m.attrib.pop(W + k, None)
    return X.tostring(clone, method="c14n")


def locate(root, n):
    """Location in the original document, including XML cells rather than visual merged cells."""
    node = list(root.iter(W + "t"))[n - 1]
    table = next(node.iterancestors(W + "tbl"), None)
    if table is not None:
        cell = next(node.iterancestors(W + "tc"), None)
        row = next(node.iterancestors(W + "tr"), None)
        if cell is not None and row is not None:
            index = list(root.iter(W + "tbl")).index(table) + 1
            i = 1 + sum(1 for _ in row.itersiblings(W + "tr", preceding=True))
            j = 1 + sum(1 for _ in cell.itersiblings(W + "tc", preceding=True))
            return f"表 {index} · 第 {i} 行第 {j} 列"
    for par in node.iterancestors(W + "p"):
        if par.getparent().tag == W + "body":
            return f"正文第 {1 + sum(1 for _ in par.itersiblings(W + 'p', preceding=True))} 段"
    return f"第 {n} 个文字节点"


def guard(a, b):
    require(a.keys() == b.keys(), "文档部件有增减，停止交付。")
    for k in a:
        if k != MAIN:
            require(a[k] == b[k], f"{k} 被修改，停止交付。")
    x, y = xml(a[MAIN]), xml(b[MAIN])
    ta = [e.text or "" for e in x.iter(W + "t")]
    tb = [e.text or "" for e in y.iter(W + "t")]
    if ta != tb:
        for n, (u, v) in enumerate(zip(ta, tb), 1):
            if u != v:
                raise ValueError(f"{locate(x, n)}文字不一致，停止交付。")
        raise ValueError("文字节点有增减，停止交付。")
    require(
        invariant(x) == invariant(y), "引用、域、表格或受保护结构发生变化，停止交付。"
    )
    return {
        "characters": sum(map(len, ta)),
        "tables": sum(1 for _ in x.iter(W + "tbl")),
        "cells": sum(1 for _ in x.iter(W + "tc")),
        "parts": len(a) - 1,
        "superscripts": sum(attr(e) == "superscript" for e in x.iter(W + "vertAlign")),
    }


def dump(data, root, path):
    changed = X.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    with ZipFile(path, "x", ZIP_DEFLATED, compresslevel=5) as z:
        for k, v in data.items():
            z.writestr(
                ZipInfo(k),
                changed if k == MAIN else v,
                compress_type=ZIP_DEFLATED,
                compresslevel=5,
            )


def run(
    source, template, directory, mode="thesis", clear=None, mapping=None, audit=False
):
    out = Path(directory)
    source, template = Path(source), Path(template)
    require(
        not out.exists() and not out.is_symlink(),
        "输出目录已存在。为保留旧版，请指定新目录。",
    )
    require(not source.samefile(template), "原稿与模板必须是不同文件。")
    if clear is not None:
        clear = clear.lstrip("#").upper()
        require(
            re.fullmatch(r"[0-9A-F]{6}", clear) and clear != "000000",
            "请指定要清除的六位非黑色 RGB 值。",
        )
    if mapping is None:
        mapping = {}
    require(
        isinstance(mapping, dict) and set(mapping) <= {"source", "template"},
        "映射仅接受 source 和 template。",
    )
    a, b = read_doc(source), read_doc(template)
    original = Document(a)
    design = Document(b)
    rows, notes, layout = project(original, design, mode, clear, mapping)
    if mode == "journal" and any(k.startswith("word/header") for k in a):
        notes.append("原稿包含页眉，转投时请特别检查旧刊名。")
    if not rows:
        notes.append("没有可处理的非空顶层段落。")
    log = {
        "version": VERSION,
        "mode": mode,
        "audit": audit,
        "original": source.name,
        "template": template.name,
        "rows": rows,
        "notes": notes,
        "margins": layout,
        "clear": clear,
        "changed": sum(bool(row["changes"]) for row in rows),
        "review": sum(bool(row["review"]) for row in rows),
        "characters": len(text(original.body)),
    }
    out.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=out.parent, prefix=".tf-") as tmp:
        staging = Path(tmp) / "report"
        staging.mkdir()
        if not audit:
            require(
                any(row["example"] for row in rows),
                "找不到可匹配段落，请先预检并指定段落映射。",
            )
            candidate = staging / "换版副本.docx"
            dump(a, original.root, candidate)
            saved = read_doc(candidate)
            log["checked"] = guard(a, saved)
            require(
                X.tostring(xml(saved[MAIN]), method="c14n")
                == X.tostring(original.root, method="c14n"),
                "保存结果与计划不符，请检查格式。",
            )
            log["sha256"] = digest(candidate.read_bytes())
            second, _, m2 = project(Document(saved), design, mode, clear, mapping)
            require(
                not m2 and not any(r["changes"] for r in second),
                "复查发现重复排版仍有变化，停止交付。",
            )
        report = json.dumps(log, ensure_ascii=False, indent=2)
        (staging / "换版记录.json").write_text(report, encoding="utf8")
        shell = (
            Path(__file__).resolve().parents[1] / "assets" / "proof.html"
        ).read_text(encoding="utf8")
        (staging / "换版报告.html").write_text(
            shell.replace(
                "/*DATA*/",
                report.replace("<", r"\u003c")
                .replace(">", r"\u003e")
                .replace("&", r"\u0026"),
            ),
            encoding="utf8",
        )
        require(not out.exists(), "目标目录已创建，停止覆盖。")
        staging.rename(out)
    return log


def main():
    parser = argparse.ArgumentParser(description="ThesisFit 论文换版 " + VERSION)
    sub = parser.add_subparsers(dest="action", required=True)
    for name in ("audit", "fit"):
        cmd = sub.add_parser(name)
        cmd.add_argument("source", type=Path)
        cmd.add_argument("template", type=Path)
        cmd.add_argument("--out", required=True, type=Path)
        cmd.add_argument("--mode", choices=("thesis", "journal"), default="thesis")
        cmd.add_argument("--clear-body-color", metavar="RGB")
        cmd.add_argument("--map", type=Path)
    verify = sub.add_parser("verify")
    verify.add_argument("source")
    verify.add_argument("candidate")
    args = parser.parse_args()
    try:
        if args.action == "verify":
            print(
                json.dumps(
                    guard(read_doc(args.source), read_doc(args.candidate)),
                    ensure_ascii=False,
                )
            )
        else:
            mapping = (
                json.loads(args.map.read_text(encoding="utf-8-sig")) if args.map else {}
            )
            log = run(
                args.source,
                args.template,
                args.out,
                args.mode,
                args.clear_body_color,
                mapping,
                args.action == "audit",
            )
            label = "拟调整" if log["audit"] else "已调整"
            print(
                f"{label} {log['changed']} 段，待确认 {log['review']} 段。报告见 {args.out / '换版报告.html'}"
            )
    except (
        ValueError,
        OSError,
        RuntimeError,
        BadZipFile,
        X.XMLSyntaxError,
        TypeError,
    ) as err:
        print(f"ThesisFit · {err}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
