"""Index writable slots and immutable record areas by their Office XML coordinates."""
from __future__ import annotations

import re
from zipfile import ZipFile

from .rules import load_rules
from .source_parser import method_identity, revision, style_names, w, word_heading, word_text, xml, xp

RUNTIME = re.compile(
    r"批[号號]|有效期|设备编号|儀器編號|计量|校准|温度|湿度|房间|称量条|实测|实际|判定|"
    r"原始数据|保存路径|检测目的|运行编号|序列号|页码|签名|日期|签字|质量标准|试验结果|"
    r"batch|lot no|expir|calibrat|humidity|weighing strip|measured|actual|judg|"
    r"room|instrument no|raw data|signature|storage path|test purpose|result|pages", re.I)
CHECK = re.compile(r"[□☐☑☒√✓]|_{2,}|^\s*(?:rpm|min|mL|μL)(?:\s+(?:rpm|min|mL|μL))*\s*$")
FIXED = re.compile(r"职责|responsibilit|分发|distribution|签名|signature|变更历史|revision history|brief description", re.I)
CAPTION = re.compile(r"^(?:图\s*\d|fig(?:ure)?\.?\s*\d)", re.I)
NOTE = re.compile(r"^\s*(?:备注|注[:：]|note\b)", re.I)
META = re.compile(r"文件编号|文件号|document\s*(?:no|number)|版本号|revision|文件名称|document\s+title", re.I)
PROCEDURE = re.compile(r"操作步骤|operation procedure|配制过程|preparation procedure|限度|criterion|criteria", re.I)
HEADER_COLUMN = re.compile(r"名称|厂家|品牌|型号|规格|货号|配制|组成|时间|流速|流动相|参数|级别|类型|序号|编号|备注|"
                           r"name|manufacturer|brand|model|spec|catalog|preparation|time|flow|phase|parameter|grade|type|no\.|comment|"
                           r"\b[AB]\s*%|曲线|curve|进样|体积|针数|volume|injection|限度|标准|criteria|储存|storage|"
                           r"有效期|expiry|波长|wavelength|柱温|temperature|梯度|gradient|质谱|离子|扫描|m/z|"
                           r"scan|mass|ion|step|步骤", re.I)
SHARED = [
    ("ms", r"质谱|mass\s*spectrom|离子源|扫描模式|毛细管|锥孔|去溶剂|\bMS\b"),
    ("equipment", r"关键设备|critical equipment|equipment"),
    ("consumables", r"耗材|consum|色谱柱|\bcolumn\b"),
    ("reagents", r"关键试剂|critical reagent"),
    ("solutions", r"溶液|试液|solutions?|mobile phase"),
    ("preparation", r"样品处理|样品制备|sample preparation|蛋白变性还原|烷基化|酶切"),
    ("system_suitability", r"系统适用性|system suitability|\bSST\b"),
    ("chromatography", r"色谱条件|chromatographic|洗脱梯度|elution gradient|gradient|instrument operation|方法参数|method parameters"),
    ("sequence", r"进样序列|injection sequence"),
    ("calculation", r"数据处理|data processing|calculation|计算"),
]


def group(text):
    for key, pattern in SHARED:
        if re.search(pattern, text, re.I):
            return key
    return None


def text_cell(cell):
    return "\n".join(word_text(p).strip() for p in cell.findall(w("p"))).strip()


def has_figure(node):
    return bool(xp(node, ".//w:drawing | .//w:pict"))


def has_control(node):
    return bool(xp(node, ".//w:sdt | .//w:ffData | .//w:fldChar | .//w:instrText"))


def row_data(table):
    return [[text_cell(c) for c in row.findall(w("tc"))] for row in table.findall(w("tr"))]


def _same_row_shape(cells, columns):
    return len(cells) == columns and not any(xp(c, "./w:tcPr/w:vMerge | ./w:tcPr/w:gridSpan") for c in cells)


def inspect_template(path, role=None, *, rules=None):
    rules = rules or load_rules()
    with ZipFile(path) as package:
        main = xml(package.read("word/document.xml"))
        body = main.find(w("body"))
        styles = style_names(package)
        contents = [word_text(p) for p in body.findall(w("p"))[:12]]
        name = path.stem.casefold()
        inferred = "record" if re.search(r"-r\d{2,}(?!\d)|记录|檢驗紀錄|record\b", name) else None
        first_body = " ".join(contents)
        if inferred is None and re.search(r"样品信息|sample information|实验室信息", first_body, re.I):
            inferred = "record"
        inferred = inferred or ("sop" if re.search(r"规程|procedure|\bsop\b", name) else None)
        if inferred and role and inferred != role:
            raise ValueError(f"Template role does not match requested {role}")
        role = role or inferred or "sop"
        slots = []
        tables = []
        section = "文档信息"

        def add(kind, label, path_coords, *, part="word/document.xml", **extra):
            sid = f"{role.upper()}:{len(slots) + 1:04d}"
            slot = {"slot_id": sid, "kind": kind, "label": label, "section": section,
                    "part": part, "address": path_coords, "protected": kind == "runtime_blank_preserve", **extra}
            slots.append(slot)
            return slot

        for part in sorted(n for n in package.namelist()
                           if re.fullmatch(r"word/(?:header|footer)\d+\.xml", n)):
            header = xml(package.read(part))
            for j, paragraph in enumerate(xp(header, ".//w:p")):
                value = word_text(paragraph).strip()
                if value and (META.search(value) or rules.document_template.search(value) or rules.placeholder.search(value)):
                    add("header_footer", value[:90], [j], part=part, preview=value[:220],
                        default="keep_template")

        blocks = list(body)
        recent = []
        for idx, block in enumerate(blocks):
            if block.tag == w("p"):
                value = word_text(block).strip()
                if has_figure(block):
                    next_caption = idx + 1 < len(blocks) and CAPTION.match(word_text(blocks[idx + 1]).strip())
                    if role == "record" and (CHECK.search(value) or not next_caption and not CAPTION.match(value)):
                        add("runtime_blank_preserve", "记录图形区", [idx])
                        continue
                    add("figure_placeholder", "历史图谱", [idx], preview=value[:180], requires_manual_figure=True)
                caption = CAPTION.match(value)
                if caption:
                    if not has_figure(block) and (idx == 0 or not has_figure(blocks[idx - 1])):
                        add("figure_placeholder", value[:90], [idx], caption_only=True, requires_manual_figure=True)
                    continue
                if word_heading(block, styles) or (len(value) < 100 and re.fullmatch(r"目的|范围|职责|参考资料|记录|变更历史", value)):
                    section = value or section
                    recent.clear()
                    if value and not revision(block) and not has_control(block):
                        add("metadata", value[:90], [idx], preview=value[:220], default="keep_template")
                    continue
                if not value:
                    if role == "record" and not xp(block, "./w:pPr/w:sectPr"):
                        add("runtime_blank_preserve", "记录空段", [idx])
                    continue
                recent.append(value[:140])
                if has_figure(block):
                    continue
                if revision(block) or has_control(block):
                    add("runtime_blank_preserve", "含待定修订", [idx])
                elif role == "record":
                    if CHECK.search(value) or has_control(block) or RUNTIME.search(value):
                        add("runtime_blank_preserve", value[:85], [idx])
                    elif PROCEDURE.search(value) and group(section):
                        add("section_text", value[:85], [idx], preview=value[:220], sync_group=group(section))
                    else:
                        add("runtime_blank_preserve", value[:85], [idx])
                elif FIXED.search(section) or NOTE.match(value) or re.search(r"Table\s*\d|^表\s*\d", value, re.I) and len(value) < 95:
                    add("section_text", value[:90], [idx], preview=value[:220], default="keep_template")
                else:
                    add("section_text", value[:80], [idx], preview=value[:220],
                        sync_group=group(value[:65]) or group(section))
            elif block.tag == w("tbl"):
                values = row_data(block)
                if not values:
                    continue
                label = recent[-1] if recent else section
                tables.append({"address": idx, "section": section, "label": label[:100],
                               "rows": len(values), "headers": values[0]})
                fixed = bool(FIXED.search(section + " " + " ".join(values[0])))
                rows = block.findall(w("tr"))
                headers = values[0]
                tail = next((j for j in range(1, len(values)) if any(NOTE.match(s) for s in values[j][:1])), len(values))
                data_rows = rows[1:tail]
                list_table = (
                    role == "sop" and not fixed and len(headers) >= 2 and bool(data_rows)
                    and all(HEADER_COLUMN.search(item) for item in headers)
                    and all(_same_row_shape(row.findall(w("tc")), len(headers)) for row in rows[:tail])
                    and not revision(block)
                    and not has_control(block) and not has_figure(block)
                    and not xp(block, ".//w:bookmarkStart | .//w:commentRangeStart")
                )
                record_group = group(f"{label} {section}")
                key_is_data = record_group in {"chromatography", "sequence", "ms"} and bool(
                    re.search(r"时间|步骤|time|step|序号|serial|A\s*%|B\s*%", headers[0], re.I))
                if list_table:
                    add("table_list", label[:90], [idx], headers=headers, data_end=tail,
                        preview=values[1:3], sync_group=group(label) or group(section),
                        preserve_critical=[i for i, cell in enumerate(values[1]) if "*" in cell])
                    continue
                is_equipment_grid = record_group in {"equipment", "consumables", "reagents", "solutions"}
                for r, row in enumerate(rows):
                    for c, cell in enumerate(row.findall(w("tc"))):
                        value = values[r][c]
                        label_cell = headers[c] if c < len(headers) else ""
                        row_key = values[r][0] if values[r] else ""
                        cell_label = (label_cell if is_equipment_grid else row_key or label_cell)[:90]
                        address = [idx, r, c]
                        if role == "record" and has_figure(cell) and (fixed or CHECK.search(value) or not value):
                            add("runtime_blank_preserve", cell_label or "记录图形区", address)
                            continue
                        for k, paragraph in enumerate(cell.findall(w("p"))):
                            if has_figure(paragraph):
                                add("figure_placeholder", "表内历史图谱", [*address, k], requires_manual_figure=True)
                        if has_figure(cell):
                            continue
                        merge_continuation = any(m.get(w("val"), "continue") == "continue"
                                                 for m in xp(cell, "./w:tcPr/w:vMerge"))
                        unsafe = merge_continuation or has_control(cell) or revision(cell)
                        if role == "record":
                            document_link = c == 1 and bool(rules.document_template.search(value))
                            field = c == 1 and bool(PROCEDURE.search(row_key)) and bool(record_group)
                            allowed = (not unsafe and not fixed and not CHECK.search(value)
                                       and (document_link or not RUNTIME.search(label_cell + " " + row_key)
                                            and (field or is_equipment_grid and r > 0 and bool(HEADER_COLUMN.search(label_cell)))))
                            if document_link and allowed:
                                add("table_kv", cell_label, address, preview=value[:220], default="keep_template")
                            elif allowed:
                                add("table_kv", cell_label, address, preview=value[:220], sync_group=record_group)
                            else:
                                add("runtime_blank_preserve", cell_label or "现场记录", address)
                        elif unsafe:
                            add("runtime_blank_preserve", cell_label or "受保护单元格", address)
                        elif fixed or (c == 0 and not (key_is_data and r > 0)) or (r == 0 and (len(headers) > 2 or not value)):
                            add("table_kv", cell_label or "模板保留", address, default="keep_template")
                        else:
                            add("table_kv", cell_label or "表格参数", address, preview=value[:220],
                                sync_group=group(label) or group(section))
        method = method_identity(path.stem, rules=rules) or next((m for t in contents if (m := method_identity(t, rules=rules))), None)
    return {"role": role, "name": path.name, "slots": slots, "tables": tables, "method": method}


def canvas_map(template):
    return {"name": template["name"], "method": template["method"], "role": template["role"],
            "slots": [{key: value for key, value in slot.items() if key in
                       {"slot_id", "kind", "label", "section", "protected", "default", "sync_group"}}
                      for slot in template["slots"]]}
