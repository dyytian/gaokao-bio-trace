#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
从各卷《README_溯源总表.md》的「总览速查」表生成可公开的逐题对照表。

设计原则：
1. 零外部依赖（xlsx 由标准库 zipfile + XML 直接构造，避免写入本机用户名元数据）。
2. 只使用相对路径，脚本本身可随交付文件夹一同公开。
3. 不生成 DOI。DOI 仅来自：原表记载 /（可选）CrossRef 标题核验。
   查不到一律留空并标注「待核」，来源分级写入「DOI来源」列。
   （2026-12-24 起移除「项目内交叉检索」：按标题前缀在邻近行找 DOI 的启发式
   会把同页其他论文的 DOI 误配给待核条目，第三版已逐条经 CrossRef 反查证伪。）
4. 输出前做敏感信息黑名单校验，命中即中止。
5. 对外公开范围为 2020–2026 新高考卷：2025–2026 为系统溯源，2020–2024 为定向回溯
   （只含已确证条目、没有全卷分母）。老高考（新课标卷）、2017–2019（浙江卷，0 条确证）、
   上海卷（全年份剔除）不在范围内，详见 write_readme() 的「对外公开范围」与「数据缺口」。
   若日后调整范围，须同时修改 PUBLIC_YEARS 与 write_readme() 里的范围说明。

用法：
    python build_public_table.py            # 离线：仅用原表记载的 DOI
    python build_public_table.py --online   # 追加 CrossRef 标题核验（单次探测，失败即跳过）
"""

import csv
import datetime
import difflib
import html
import json
import re
import sys
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path

OUT = Path(__file__).resolve().parent
ROOT = OUT.parent
VERSION = "第四版"
BUILD_DATE = "2026-12-25"
BASENAME = "高考生物真题×顶刊论文对照表-" + VERSION

# 对外公开范围：2020–2026 新高考卷。2025–2026 为系统溯源；2020–2024 为定向回溯，
# 只含已确证条目、没有全卷分母，不能与 2025–2026 并列比较逐年数量。
PUBLIC_YEARS = ("2020", "2021", "2022", "2023", "2024", "2025", "2026")

HEADERS = [
    "序号", "年份", "卷别", "卷型", "题号",
    "考查情境（概括）", "溯源论文标题", "期刊/年份", "DOI",
    "DOI来源", "关联度", "关联度记法", "确证", "备注",
]

# 输出字段中禁止出现的内容（本地路径、内网地址、内部工具字段）
BLACKLIST = [
    "file:///", "C:\\Users", "C:/Users", ".workbuddy",
    "spaceId", "folderId", "192.168.",
]

# 个人词表（用户名、昵称、地名等）不入库：放在同目录 blacklist_local.txt，一行一个，已在 .gitignore 中忽略
_LOCAL_BLACKLIST = OUT / "blacklist_local.txt"
if _LOCAL_BLACKLIST.exists():
    BLACKLIST += [
        w.strip() for w in _LOCAL_BLACKLIST.read_text(encoding="utf-8").splitlines()
        if w.strip() and not w.startswith("#")
    ]

DOI_RE = re.compile(r"10\.\d{4,9}/[A-Za-z0-9._()\-/:;\[\]]+")
MD_LINK_RE = re.compile(r"!?\[([^\]]*)\]\([^)]*\)")


def clean(text):
    """清除 markdown 标记与本地链接，压缩空白。"""
    if text is None:
        return ""
    s = str(text)
    s = MD_LINK_RE.sub(r"\1", s)
    s = re.sub(r"file:///\S+", "", s)
    s = s.replace("`", "").replace("**", "")
    s = re.sub(r"\*([^*\n]+)\*", r"\1", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def split_row(line):
    parts = line.strip().split("|")
    if parts and parts[0].strip() == "":
        parts = parts[1:]
    if parts and parts[-1].strip() == "":
        parts = parts[:-1]
    return [p.strip() for p in parts]


def extract_doi(text):
    m = DOI_RE.search(text or "")
    if not m:
        return ""
    return m.group(0).rstrip(".,;:）)]】》")


def star_count(text):
    return min(5, (text or "").count("★"))


def parse_confidence(raw):
    """归一化置信度。返回 (显示值, 星级数或 None, 记法, 备注)。

    原表混用三种记法：纯星级（★★★★ / ★★★★☆）、简写（★5）、文字等级（高/中高/待核）。
    文字等级不推断为星级，避免制造原表不存在的判定。
    """
    t = clean(raw)
    if not t:
        return "未标注", None, "未标注", ""
    m = re.fullmatch(r"[★☆\s]*★\s*([1-5])[★☆\s]*", t)
    if m:
        n = int(m.group(1))
        return "★" * n + "☆" * (5 - n), n, "星级", ""
    n = star_count(t)
    if n:
        n = min(5, n)
        extra = re.sub(r"[★☆\s]", "", t)
        extra = re.sub(r"^[\（\(/、,，:：]+", "", extra).rstrip("）) ")
        return "★" * n + "☆" * (5 - n), n, "星级", extra.strip()
    for lv in ("中高", "中", "高", "低", "待核"):
        if t.startswith(lv):
            extra = t[len(lv):].lstrip("（(、,，/ ").rstrip("）) ")
            return lv, None, "文字等级", extra.strip()
    return t, None, "文字等级", ""


def norm(text):
    return re.sub(r"[^a-z0-9]", "", (text or "").lower())


def parse_volume(dirname):
    name = dirname.replace("_论文溯源", "")
    m = re.match(r"^(\d{4})(.*)$", name)
    year, vol = (m.group(1), m.group(2)) if m else ("", name)
    if "合格考" in vol:
        kind = "合格考"
    elif any(k in vol for k in ("模", "月考", "九调", "调考", "联考")):
        kind = "模考/调研"
    elif "选考" in vol:
        kind = "选考（真题）"
    else:
        kind = "高考真题"
    return year, vol, kind


def find_index(cols, *names):
    for i, c in enumerate(cols):
        if any(n in c for n in names):
            return i
    return -1


def sort_key(rec):
    nums = re.findall(r"\d+", rec["题号"]) or ["9999"]
    return (rec["年份"], rec["卷别"], int(nums[0]))


def collect_records():
    records = []
    for readme in sorted(ROOT.glob("分卷溯源库/*/*论文溯源/README_溯源总表.md")):
        lines = readme.read_text(encoding="utf-8", errors="ignore").splitlines()
        header_at = -1
        cols = []
        for i, line in enumerate(lines):
            if not line.strip().startswith("|"):
                continue
            c = split_row(line)
            if c and c[0] == "题号" and find_index(c, "溯源论文") >= 0 and find_index(c, "DOI") >= 0:
                header_at, cols = i, c
                break
        if header_at < 0:
            print("  [跳过] 未找到速查表头:", readme.parent.name)
            continue

        ix = {
            "q": find_index(cols, "题号"),
            "scene": find_index(cols, "试题情境", "试题主题"),
            "title": find_index(cols, "溯源论文"),
            "journal": find_index(cols, "期刊"),
            "doi": find_index(cols, "DOI"),
            "star": find_index(cols, "置信度"),
        }
        year, vol, kind = parse_volume(readme.parent.name)
        j = header_at + 2
        count = 0
        prev_title = prev_journal = prev_doi = ""
        while j < len(lines) and lines[j].strip().startswith("|"):
            c = split_row(lines[j])
            j += 1

            def get(key):
                k = ix[key]
                return c[k] if 0 <= k < len(c) else ""

            q = clean(get("q"))
            title = clean(get("title"))
            scene = clean(get("scene"))
            if not q or q in ("—", "-", "–") or not title or title in ("无", "—", "-"):
                continue
            if "未检出" in scene or "未发现" in title:
                continue
            # 以「待核」开头的是占位/线索行，不是已建立的溯源映射，不进公开表
            if re.match(r"^待核", title):
                continue

            # 同卷「同上」行继承上一行（如 2026 天津 Q11/Q12、2026 江苏 Q15）
            journal = clean(get("journal"))
            doi_raw = get("doi")
            if title.startswith("同上"):
                title = prev_title
            if journal.startswith("同上"):
                journal = prev_journal
            if clean(doi_raw).startswith("同上"):
                doi_raw = prev_doi
            prev_title, prev_journal, prev_doi = title, journal, doi_raw

            star_raw = get("star")
            star_txt, stars, notation, note = parse_confidence(star_raw)
            doi = extract_doi(doi_raw)
            if stars is not None:
                confirmed = "是" if stars >= 3 else "否"
            elif star_txt == "待核":
                confirmed = "否"
            else:
                confirmed = "未分级"

            records.append({
                "年份": year, "卷别": vol, "卷型": kind, "题号": q,
                "考查情境（概括）": scene, "溯源论文标题": title,
                "期刊/年份": journal,
                "DOI": doi,
                "DOI来源": "原表记载" if doi else "",
                "关联度": star_txt,
                "关联度记法": notation,
                "确证": confirmed,
                "备注": note,
                "_stars": stars,
                "_file": readme.parent.name,
            })
            count += 1
        print(f"  {count:3d} 行  {readme.parent.name}")
    records.sort(key=sort_key)
    return records


def crossref_probe():
    try:
        req = urllib.request.Request(
            "https://api.crossref.org/works?rows=1",
            headers={"User-Agent": "public-table-builder/1.0 (educational research)"},
        )
        with urllib.request.urlopen(req, timeout=6) as resp:
            return resp.status == 200
    except Exception as e:
        print("  [网络不可用，跳过 CrossRef]", type(e).__name__)
        return False


def _crossref_query(title):
    if not title or len(norm(title)) < 20:
        return ""
    url = "https://api.crossref.org/works?rows=3&query.title=" + urllib.parse.quote(title[:180])
    try:
        req = urllib.request.Request(
            url, headers={"User-Agent": "public-table-builder/1.0 (educational research)"}
        )
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.load(resp)
        target = norm(title)
        best, score = "", 0.0
        for item in data.get("message", {}).get("items", []):
            cand = (item.get("title") or [""])[0]
            ratio = difflib.SequenceMatcher(None, target, norm(cand)).ratio()
            if ratio > score:
                best, score = (item.get("DOI") or ""), ratio
        return best if score >= 0.88 else ""
    except Exception:
        return ""


def crossref_lookup(title):
    """先用完整标题；若原表标题带中文附注，回退到首个括号前的英文主体再试一次。"""
    candidates = [title]
    cut = re.split(r"[（(]", title)[0].strip()
    if len(cut) >= 20 and cut != title:
        candidates.append(cut)
    for t in candidates:
        d = _crossref_query(t)
        if d:
            return d
    return ""


def crossref_fetch_by_doi(doi):
    """按 DOI 反查正式标题，用于闭环核验，返回 (标题, 相似度基准文本)。"""
    url = "https://api.crossref.org/works/" + urllib.parse.quote(doi, safe="")
    try:
        req = urllib.request.Request(
            url, headers={"User-Agent": "public-table-builder/1.0 (educational research)"}
        )
        with urllib.request.urlopen(req, timeout=8) as resp:
            item = json.load(resp).get("message", {})
        title = (item.get("title") or [""])[0]
        container = (item.get("container-title") or [""])[0]
        return title, container
    except Exception:
        return "", ""


def fill_doi_online(records):
    if not crossref_probe():
        return 0
    filled, tried = 0, 0
    for r in records:
        if r["DOI"] or tried >= 45:
            continue
        if r["确证"] == "否":
            continue
        tried += 1
        d = crossref_lookup(r["溯源论文标题"])
        if not d:
            continue
        official, container = crossref_fetch_by_doi(d)
        nt, no = norm(r["溯源论文标题"]), norm(official)
        if official and no and (no in nt or nt.startswith(no)):
            ratio = 1.0
        else:
            ratio = difflib.SequenceMatcher(None, nt, no).ratio() if official else 0.0
        # 反查失败不剔除（避免网络波动误删），如实记录核验状态
        r["_cr_title"] = official
        r["_cr_journal"] = container
        r["_cr_ratio"] = f"{ratio:.2f}" if official else "未反查"
        r["DOI"], r["DOI来源"] = d, "CrossRef 标题核验"
        filled += 1
    return filled


def validate(records):
    problems = []
    for i, r in enumerate(records, 1):
        for k, v in r.items():
            if k.startswith("_") or not isinstance(v, str):
                continue
            for bad in BLACKLIST:
                if bad.lower() in v.lower():
                    problems.append((i, k, bad, v[:80]))
        if r["DOI"] and not re.fullmatch(r"10\.\d{4,9}/\S+", r["DOI"]):
            problems.append((i, "DOI", "格式非法", r["DOI"]))
        if r["年份"] not in PUBLIC_YEARS:
            problems.append((i, "年份", "超出对外公开范围", r["年份"]))
    return problems


def col_letter(n):
    s = ""
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def xesc(s):
    return html.escape(str(s), quote=False)


def write_xlsx(path, headers, rows):
    n = len(rows) + 1
    last = col_letter(len(headers))

    def cell(ref, value, style):
        return (f'<c r="{ref}" s="{style}" t="inlineStr">'
                f'<is><t xml:space="preserve">{xesc(value)}</t></is></c>')

    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
           f'<dimension ref="A1:{last}{n}"/>',
           '<sheetViews><sheetView workbookViewId="0">',
           '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>',
           '</sheetView></sheetViews>',
           '<sheetFormatPr defaultRowHeight="15"/>',
           '<cols>']
    widths = [6, 7, 24, 13, 9, 52, 62, 26, 34, 18, 11, 12, 9, 26]
    for i, w in enumerate(widths[:len(headers)], 1):
        out.append(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>')
    out.append('</cols><sheetData>')
    out.append('<row r="1">' + "".join(
        cell(f"{col_letter(i)}1", h, 1) for i, h in enumerate(headers, 1)) + '</row>')
    for ri, row in enumerate(rows, 2):
        out.append(f'<row r="{ri}">' + "".join(
            cell(f"{col_letter(i)}{ri}", v, 0) for i, v in enumerate(row, 1)) + '</row>')
    out.append('</sheetData>')
    out.append(f'<autoFilter ref="A1:{last}{n}"/>')
    out.append('</worksheet>')
    sheet = "".join(out)

    content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''
    root_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''
    workbook = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="逐题对照表" sheetId="1" r:id="rId1"/></sheets></workbook>'''
    wb_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>'''
    styles = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2F5597"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>'''
    ts = BUILD_DATE + "T00:00:00Z"
    core = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>高考生物真题×顶刊论文对照表 {VERSION}</dc:title>
<dc:creator>新高考生物试题与顶刊论文相关性研究</dc:creator>
<cp:lastModifiedBy>新高考生物试题与顶刊论文相关性研究</cp:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">{ts}</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">{ts}</dcterms:modified>
</cp:coreProperties>'''
    app = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>public-table-builder</Application></Properties>'''

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in [
            ("[Content_Types].xml", content_types), ("_rels/.rels", root_rels),
            ("xl/workbook.xml", workbook), ("xl/_rels/workbook.xml.rels", wb_rels),
            ("xl/worksheets/sheet1.xml", sheet), ("xl/styles.xml", styles),
            ("docProps/core.xml", core), ("docProps/app.xml", app),
        ]:
            z.writestr(name, data.encode("utf-8"))


def write_csv(path, headers, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(headers)
        w.writerows(rows)


def write_readme(path, records, online_used):
    total = len(records)
    confirmed = sum(1 for r in records if r["确证"] == "是")
    ungraded = sum(1 for r in records if r["确证"] == "未分级")
    rejected = sum(1 for r in records if r["确证"] == "否")
    with_doi = sum(1 for r in records if r["DOI"])
    real = sum(1 for r in records if r["卷型"] in ("高考真题", "选考（真题）") and r["确证"] == "是")
    src = {}
    for r in records:
        k = r["DOI来源"] or "待核"
        src[k] = src.get(k, 0) + 1
    src_txt = "\n".join(f"| {k} | {v} |" for k, v in sorted(src.items(), key=lambda x: -x[1]))
    years = sorted({r["年份"] for r in records if r["年份"]})
    vols = len({r["卷别"] for r in records})
    n_recent = sum(1 for r in records if r["年份"] in ("2025", "2026"))
    n_early = total - n_recent
    per_year = {}
    for r in records:
        per_year[r["年份"]] = per_year.get(r["年份"], 0) + 1
    early_txt = "、".join(f"{y}={per_year.get(y, 0)}" for y in ("2020", "2021", "2022", "2023", "2024"))
    vols_2025 = len({r["卷别"] for r in records if r["年份"] == "2025"})
    vols_2026 = len({r["卷别"] for r in records if r["年份"] == "2026" and r["卷型"] in ("高考真题", "选考（真题）")})
    mock_2026 = len({r["卷别"] for r in records if r["年份"] == "2026" and r["卷型"] == "模考/调研"})

    def md(s, limit=90):
        return s.replace("|", "／").replace("\n", " ")[:limit]

    cr_rows = [r for r in records if r["DOI来源"] == "CrossRef 标题核验"]
    cr_txt = "\n".join(
        f"| {r['年份']} {md(r['卷别'])} Q{md(r['题号'], 12)} | {r['DOI']} | "
        f"{md(r.get('_cr_title', ''), 70)} | {r.get('_cr_ratio', '未反查')} |"
        for r in cr_rows
    ) or "| — | — | 本次未启用联网核验 | — |"
    todo_rows = [r for r in records if not r["DOI"]]
    todo_txt = "\n".join(
        f"| {r['年份']} {md(r['卷别'])} Q{md(r['题号'], 12)} | {md(r['溯源论文标题'], 70)} | "
        f"{md(r['期刊/年份'], 30)} |"
        for r in todo_rows
    ) or "| — | 无待核条目 | — |"

    text = f"""# 高考生物真题 × 顶刊论文对照表 · {VERSION}

> 生成日期：{BUILD_DATE}　|　数据版本：{VERSION}　|　许可：CC BY-NC-SA 4.0（见 `LICENSE.txt`）

## 这是什么

逐题登记新高考生物试题与原始研究论文的对应关系，供教研比对、检索与核查使用。
**本表不含**试题原文、答案、解析、题目图片、论文全文 PDF，也不含任何第三方题库整理稿。
「考查情境（概括）」为对题目素材的简述，不是题干复制。

## 对外公开范围：2020–2026 新高考卷

本表收录 **2020–2026 年新高考生物卷**中已确证的逐题记录，共 {total} 条：

- **2025–2026 年（系统溯源，{n_recent} 条）**：2025 年 {vols_2025} 卷、2026 年 {vols_2026} 个高考/选考卷别（另含 {mock_2026} 套模考/调研），逐卷筛查、逐题溯源。
- **2020–2024 年（定向回溯，{n_early} 条）**：{early_txt}，只覆盖已确证的科研情境题，**没有全卷分母**，不是全量。

**不包含**：老高考（新课标卷，新疆·西藏）；2017–2019 年（仅浙江卷，首轮筛查 0 条确证）；上海卷（全年份剔除）；2026 年未到手的福建、海南卷；以及各年尚未溯源的卷别（详见「数据缺口」）。

请勿用本表推导「一年比一年多」「覆盖率逐年上升」等跨年趋势结论：2020–2024 只有零星回溯案例，与 2025–2026 的系统溯源不可比。

## 论文解读（2025–2026 陕晋宁青 / 陕晋青宁卷）

`论文解读/` 收录 16 篇纯论文解读（2025 卷 7 篇 + 2026 卷 9 篇）：书目信息、摘要中文翻译、关键结果、教学要点。
**不含**试题原文、题干、选项、标准答案、解析、题目图片、论文全文 PDF 与本地路径。文件名的 Q 编号仅用于与对照表交叉定位。
其中 14 篇文末附有机制示意图（AI 生成、非论文原图，共 22 张，存于 `论文解读/机制示意图/`）。
详见 `论文解读/README.md`。星级与确证判定仍以本对照表为准。

## 数据概况

| 指标 | 数值 |
|---|---:|
| 记录总数 | {total} |
| 「确证」（星级 ≥ ★★★） | {confirmed} |
| 「未分级」（原表用文字等级，未折算星级） | {ungraded} |
| 「否」（低于三星或明确标待核） | {rejected} |
| 含 DOI 的记录 | {with_doi}（{round(with_doi * 100 / total) if total else 0}%） |
| 覆盖年份 | {"、".join(years)} |
| 覆盖卷别 | {vols} |
| 仅计高考真题/选考卷的确证记录 | {real} |

口径说明：本表按「逐题记录」统计，卷型列区分高考真题、选考、模考/调研、合格考。
各卷原始速查表混用三种置信度记法——纯星级、简写「★5」、文字等级「高/中高」；
文字等级**不折算为星级**，以免制造原表不存在的判定，故单列「未分级」。
不同资料里出现过的 35 / 97 / 100 / 101 / 119 等数字，分别来自不同时点与不同卷型口径
（是否含模考、是否含 2020–2024 定向回溯）；**本表只采用上表口径**，
请勿与其他文档的数字直接相加或互换。

## 字段说明

| 字段 | 含义 |
|---|---|
| 卷型 | 高考真题 / 选考（真题）/ 模考·调研 / 合格考。模考类记录仅供教研参考 |
| 题号 | 原卷题号；以「/」分隔的表示同卷多题共用同一论文 |
| 考查情境（概括） | 题目素材的简述，非题干原文 |
| 溯源论文标题 | 原始研究论文标题；部分中文期刊论文无英文标题 |
| 期刊/年份 | 原表记载的期刊与发表年份 |
| DOI | 论文数字对象标识符，可拼 `https://doi.org/<DOI>` 访问 |
| DOI来源 | 见下节，用于判断可信度 |
| 关联度 | 星级（★★★★★ 形式）；若原表用文字等级则原样保留「高 / 中高 / 待核」 |
| 关联度记法 | 「星级」/「文字等级」/「未标注」，用于区分上列数值的来源 |
| 确证 | 「是」= 星级 ≥ ★★★；「否」= 低于三星或明确标待核；「未分级」= 原表为文字等级，不折算 |
| 备注 | 原表置信度列中的附加说明（已清洗） |

## DOI 来源分级

本表**不生成、不推测 DOI**。所有 DOI 均有可追溯来源：

| 来源 | 条数 |
|---|---:|
{src_txt}

- **原表记载**：各卷溯源总表速查表中已写明的 DOI，可信度最高。
- **CrossRef 标题核验**：按论文标题查询 CrossRef，仅当标题规范化相似度 ≥ 0.88 时采纳。{"（本次已启用）" if online_used else "（本次未启用）"}
- **待核**：尚无可靠来源，DOI 留空。请自行按论文标题检索，勿据空值推测。

> 注意：DOI 存在不等于已逐篇访问出版商页面核对全文。本表仅保证标识符来源可追溯，
> 不对每篇论文的正文内容作逐条复核。

## 关联度判定标准

| 星级 | 判定 |
|---|---|
| ★★★★★ | 研究对象、关键分子/基因名、实验设计逻辑、结论方向四项全部对应 |
| ★★★★☆ | 四项中三项对应 |
| ★★★☆☆ | 两项对应，或仅机制骨架一致 |
| ★★☆☆☆ 及以下 | 仅主题相似，列为待核，「确证」记为「否」 |

原表中的「高 / 中高」等文字等级无对应星级换算规则，本表保留原文并记为「未分级」，
使用者不应自行按字面把它等同于五星。

## 使用与免责

1. 本表是**个人教研判断**，不是教育考试机构或命题组的官方结论，不代表命题来源已被官方确认。
2. 标注「否」及「待核」的记录不得作为定论引用。
3. 试卷权属归相应考试机构；论文版权归各出版商与作者。本表仅登记事实性书目信息与对照判断，
   不含受版权保护的正文，使用者如需原文请自行通过合法渠道获取。
4. 引用请标注：新高考生物试题与顶刊论文相关性研究《高考生物真题×顶刊论文对照表 {VERSION}》，并遵守 CC BY-NC-SA 4.0（署名、非商业性使用、相同方式共享）。

## 数据缺口：目前还缺哪些省份年份

本表是**逐题溯源记录**，不等于已覆盖全部试卷。截至 2026-12-25 情况如下，欢迎提供可公开访问的权威来源线索；**不接收试题原文、答案、解析、题目图片或论文全文**。

### 1. 不在本表范围

- **老高考（新课标卷，新疆·西藏）**：2025、2026 新课标卷已移出，不在本表。
- **2017–2019 年**：仅浙江卷（4 月/11 月，2019 为 4 月/10 月）共 6 卷 198 题，首轮筛查未发现确证直接关联，表中无记录。
- **上海卷**：2022–2024 及 2025 网络补录均已按决定剔除，全年份不在本表。

### 2. 2020–2024 年：只有定向回溯，不是全量

| 年份 | 已筛查卷数 | 已筛查题数 | 本表确证 | 已确证题目 |
|---|---:|---:|---:|---|
| 2020 | 6 | 148 | 3 | 北京 Q19、山东 Q22/Q25 |
| 2021 | 14 | 336 | 1 | 广东 Q22 |
| 2022 | 14 | 323 | 4 | 山东 Q3、北京 Q21、河北 Q24、海南 Q20 |
| 2023 | 14 | 307 | 6 | 江苏 Q10/Q20、北京 Q20/Q21、河北 Q22、辽宁 Q25 |
| 2024 | 19 | 412 | 7 | 重庆 Q4、广东 Q21、江苏 Q21/Q22、北京 Q11、河北 Q22、湖北 Q12 |
| 合计 | 67 | 1526 | 21 | — |

2020–2024 共 67 卷 1526 题只做了首轮筛查（按「论文改编特征」筛出科研情境题，再逐题反查），未逐题穷尽检索；表中 21 条是已确证部分，其余科研情境题仍为「待核线索」，未列入本表。2022 年福建检索文本仅 13/21 题。**这五年没有全卷分母，请勿用本表比较逐年数量。**

### 3. 2025 年：已入库 16 卷，未纳入 8 个卷别

已入库并逐题溯源（16 卷）：山东、陕晋宁青、黑吉辽蒙、江苏、河北、湖北、北京、广东、河南、湖南、云南、甘肃、四川、安徽、重庆、贵州。

未纳入：
- **浙江、江西、广西**：网络补录，尚未逐题溯源；
- **天津、海南、福建**：原件在手，尚未拆题；
- **新课标（新疆·西藏）**：老高考，已移出；
- **上海**：已剔除。

卷内缺口：重庆卷仅非选择题入库（缺 1–15）。

### 4. 2026 年：25 个卷别中已到手 22 个

2026 年生物按 25 个卷别计（浙江一年两考计 2 卷，含新课标老高考卷）；其中新高考卷 24 个，已到手 21 个，未到手 3 个（上海、福建、海南）；新课标卷（老高考）已移出本表。

- **整卷未到手（3 个卷别）**：上海、福建、海南。
- **已到手未全卷溯源（7 个卷别）**：云南、四川、安徽、山东、河北、河南、湖南。
- **单题溯源（2 个卷别）**：江西（仅第 7 题）、贵州（仅第 10 题）。
- **首轮部分收录（2 个卷别）**：广西（2 题）、江苏（5 题；本地卷面为 9 页残卷，缺 10 题）。
- **已完成首轮筛查**：北京（21 题完结，确证 4 题）、天津（首轮筛查 9 道科研情境题，确证 7 题）。
- **模考/合格考**：武汉九调、华师一附中 4 月月考、西工大 15 模 3 套模考，黑龙江 1 月合格考 1 套（0 条确证），卷型列已标注，仅供教研参考。

上述卷别的记录只覆盖已筛查的题目，**不代表该卷其余题目没有溯源**；未筛查题号不列入本表。

### 5. 其他限制

- 上述「部分收录」的卷别多只有题干，暂无答案与解析。
- 表中 {len(todo_rows)} 条记录尚未锁定唯一 DOI，标为「待核」（见附录 B）；{ungraded} 条关联度为「未分级」（原始记录用文字等级，未折算星级）。

> 如果你手上有上述卷别的**官方或权威公开来源链接**，欢迎开 Issue 只提供链接与卷别说明。请勿在 Issue 中粘贴试题原文、答案、解析、题目图片或论文全文 PDF。

## 附录 A：联网核验补全的 DOI（逐条可复核）

以下条目原表 DOI 列为空，经 CrossRef 按论文标题检索、再按所得 DOI 反查正式标题得到。
「相似度」为反查标题与原表标题的规范化比对值；低于 0.85 或显示「未反查」的请人工复核后使用。
**本表不因联网核验成功就免除核查责任**。

| 题目 | DOI | 反查标题（CrossRef） | 相似度 |
|---|---|---|---|
{cr_txt}

## 附录 B：仍待核的条目

以下条目缺少可验证的 DOI，多为中文期刊论文、学位论文或专利资料，CrossRef 未收录或标题不足以唯一锁定。
**本表不推测、不编造 DOI**，请按论文标题自行检索。

| 题目 | 论文标题 | 期刊/年份 |
|---|---|---|
{todo_txt}

## 文件清单

| 文件 | 说明 |
|---|---|
| `{BASENAME}.xlsx` | Excel 版，首行冻结、自动筛选 |
| `{BASENAME}.csv` | UTF-8 BOM，与 xlsx 数据完全一致 |
| `build_public_table.py` | 生成脚本（零依赖、相对路径、可核查数据来源） |
| `论文解读/` | 部分论文的解读与机制示意图（AI 生成，非论文原图），见该目录 `README.md` |
| `LICENSE.txt` | 许可声明 |
| `数据说明.md` | 本文件 |
"""
    path.write_text(text, encoding="utf-8")


def main():
    online = "--online" in sys.argv
    print("=== 1. 抽取各卷速查表 ===")
    records = collect_records()
    print("  合计记录:", len(records))

    print("=== 1b. 限定对外范围 2020–2026 ===")
    before = len(records)
    records = [r for r in records if r["年份"] in PUBLIC_YEARS]
    print(f"  排除 {before - len(records)} 条范围外记录；保留 {len(records)} 条")

    if online:
        print("=== 2. CrossRef 标题核验 ===")
        n = fill_doi_online(records)
        print("  联网补全:", n)

    print("=== 3. 敏感信息校验 ===")
    problems = validate(records)
    if problems:
        for p in problems[:20]:
            print("  [拦截]", p)
        raise SystemExit("存在敏感内容或非法 DOI，已中止，未写出任何交付文件。")
    print("  通过：无本地路径 / 身份信息 / 内部通道 / 非法 DOI")

    rows = []
    for i, r in enumerate(records, 1):
        r["序号"] = str(i)
        rows.append([r.get(h, "") for h in HEADERS])

    xlsx = OUT / (BASENAME + ".xlsx")
    csvp = OUT / (BASENAME + ".csv")
    readme = OUT / "数据说明.md"
    write_xlsx(xlsx, HEADERS, rows)
    write_csv(csvp, HEADERS, rows)
    write_readme(readme, records, online)
    # README 是数据说明的首页副本，一并重生成，避免两份文档日后不同步
    (OUT / "README.md").write_text(
        readme.read_text(encoding="utf-8")
        + "\n> 本文件为 `数据说明.md` 的首页副本，内容一致，供 GitHub 仓库首页展示。\n",
        encoding="utf-8",
    )

    print("=== 4. 输出 ===")
    for p in (xlsx, csvp, readme, OUT / "README.md"):
        print(f"  {p.name}  {p.stat().st_size:,} bytes")
    print("  确证(星级≥3):", sum(1 for r in records if r["确证"] == "是"))
    print("  未分级(文字等级):", sum(1 for r in records if r["确证"] == "未分级"))
    print("  否      :", sum(1 for r in records if r["确证"] == "否"))
    print("  含 DOI  :", sum(1 for r in records if r["DOI"]))
    for k in ("原表记载", "CrossRef 标题核验"):
        print(f"    {k}:", sum(1 for r in records if r["DOI来源"] == k))
    print("  待核    :", sum(1 for r in records if not r["DOI"]))


if __name__ == "__main__":
    main()
