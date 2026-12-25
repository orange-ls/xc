"""xlsx 局部改写：只新增/替换一个 worksheet 部件，其余部件按原字节保留。

openpyxl 整本 load_workbook+save 会清掉公式缓存值(<v>)并重写外部链接，导致销售明细等
sheet 被破坏；这里改为把 xlsx 当 zip 处理，只动 workbook.xml/rels/Content_Types 与
目标 sheet 部件，样式从独立模板工作簿合并进原 styles.xml。
"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile
from pathlib import Path
from typing import Callable

from openpyxl import Workbook

MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
WS_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'
CALC_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain'
WS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
CALC_PART = 'xl/calcChain.xml'
WORKBOOK = 'xl/workbook.xml'
WORKBOOK_RELS = 'xl/_rels/workbook.xml.rels'
CONTENT_TYPES = '[Content_Types].xml'
STYLE_ORDER = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs',
               'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst']


class PatchError(Exception):
    pass


def sheet_names(path: Path) -> list[str]:
    """从 zip 的 workbook.xml 读 sheet 名，不经过 openpyxl 也不改动文件。"""
    with zipfile.ZipFile(path) as zin:
        xml = zin.read(WORKBOOK).decode('utf-8')
    return [m.group(1) for m in re.finditer(r'<sheet\b[^>]*\bname="([^"]*)"', xml)]


def _build_template(sheet_name: str, rows: list, write_sheet: Callable) -> tuple[str, str]:
    """在独立工作簿里生成目标 sheet，返回 (sheet_xml, styles_xml)。"""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    write_sheet(ws, rows)
    ws.sheet_properties.tabColor = 'FFC000'
    buf = io.BytesIO()
    wb.save(buf)
    with zipfile.ZipFile(io.BytesIO(buf.getvalue())) as tpl:
        return (tpl.read('xl/worksheets/sheet1.xml').decode('utf-8'),
                tpl.read('xl/styles.xml').decode('utf-8'))


def _inner(xml: str, tag: str) -> str:
    match = re.search(rf'<{tag}\b[^>]*>(.*?)</{tag}>', xml, re.S)
    return match.group(1) if match else ''


def _blocks(fragment: str, tag: str) -> list[str]:
    return re.findall(rf'<{tag}\b[^>]*?(?:/>|>.*?</{tag}>)', fragment, re.S)


def _append_section(xml: str, tag: str, blocks: list[str]) -> str:
    """把 blocks 追加到原 styles.xml 的 tag 节点内；节点不存在时按 schema 顺序插入。"""
    if not blocks:
        return xml
    match = re.search(rf'<{tag}\b([^>]*?)(/>|>(.*?)</{tag}>)', xml, re.S)
    if match:
        attrs, inner = match.group(1), match.group(3) or ''
        if 'count="' in attrs:
            attrs = re.sub(r'\bcount="(\d+)"',
                           lambda m: f'count="{int(m.group(1)) + len(blocks)}"', attrs, count=1)
        else:
            attrs = f'{attrs} count="{len(blocks)}"'
        body = f'<{tag}{attrs}>{inner}{"".join(blocks)}</{tag}>'
        return xml[:match.start()] + body + xml[match.end():]
    order = STYLE_ORDER.index(tag)
    position = len(xml)
    for later in STYLE_ORDER[order + 1:]:
        found = re.search(rf'<{later}\b', xml)
        if found and found.start() < position:
            position = found.start()
    close = xml.rfind('</styleSheet>')
    if close != -1:
        position = min(position, close)
    body = f'<{tag} count="{len(blocks)}">{"".join(blocks)}</{tag}>'
    return xml[:position] + body + xml[position:]


def _merge_styles(original: str, template: str) -> tuple[str, dict[int, int]]:
    """把模板 styles.xml 的 numFmts/fonts/fills/borders/cellXfs 追加到原文件，返回样式索引映射。"""
    num_map: dict[int, int] = {}
    orig_custom = [int(x) for x in re.findall(r'<numFmt\b[^>]*\bnumFmtId="(\d+)"', _inner(original, 'numFmts'))]
    next_num = max(orig_custom + [163]) + 1
    num_fmts = []
    for block in _blocks(_inner(template, 'numFmts'), 'numFmt'):
        old = int(re.search(r'\bnumFmtId="(\d+)"', block).group(1))
        if old < 164:
            continue  # 内置格式无需重复声明
        num_map[old] = next_num
        num_fmts.append(re.sub(r'\bnumFmtId="\d+"', f'numFmtId="{next_num}"', block, count=1))
        next_num += 1

    offsets = {}
    added = {}
    for tag in ('fonts', 'fills', 'borders'):
        blocks = _blocks(_inner(template, tag), tag[:-1])
        offsets[tag] = len(re.findall(rf'<{tag[:-1]}\b', _inner(original, tag)))
        added[tag] = blocks

    tpl_xfs = _blocks(_inner(template, 'cellXfs'), 'xf')
    xf_offset = len(re.findall(r'<xf\b', _inner(original, 'cellXfs')))
    new_xfs = []
    for block in tpl_xfs:
        match = re.match(r'(<xf\b[^>]*?)(/>|>)', block, re.S)
        head = match.group(1)
        for attr, tag in (('fontId', 'fonts'), ('fillId', 'fills'), ('borderId', 'borders')):
            head = re.sub(rf'\b{attr}="(\d+)"',
                          lambda m, a=attr, off=offsets[tag]: f'{a}="{int(m.group(1)) + off}"', head)
        head = re.sub(r'\bnumFmtId="(\d+)"',
                      lambda m: f'numFmtId="{num_map.get(int(m.group(1)), int(m.group(1)))}"', head)
        head = re.sub(r'\bxfId="\d+"', 'xfId="0"', head)
        new_xfs.append(head + match.group(2) + block[len(match.group(0)):])

    merged = original
    merged = _append_section(merged, 'numFmts', num_fmts)
    for tag in ('fonts', 'fills', 'borders'):
        merged = _append_section(merged, tag, added[tag])
    merged = _append_section(merged, 'cellXfs', new_xfs)
    style_map = {i: xf_offset + i for i in range(len(tpl_xfs))}
    return merged, style_map


def _remap_sheet(sheet_xml: str, style_map: dict[int, int]) -> str:
    return re.sub(r'(<c\b[^>]*\bs=")(\d+)(")',
                  lambda m: f'{m.group(1)}{style_map.get(int(m.group(2)), int(m.group(2)))}{m.group(3)}',
                  sheet_xml)


def _attr(tag: str, name: str) -> str | None:
    match = re.search(rf'\b{re.escape(name)}="([^"]*)"', tag)
    return match.group(1) if match else None


def _rels_of(parts: dict[str, bytes], target: str) -> str:
    """xl/workbook.xml.rels 中 Target 对应的包内部件路径。"""
    if target.startswith('/'):
        return target.lstrip('/')
    return posixpath.normpath(posixpath.join('xl', target))


def patch_xlsx(target: Path, destination: Path, sheet_name: str, rows: list,
               write_sheet: Callable) -> None:
    """复制 target 到 destination，只新增/替换名为 sheet_name 的 sheet。"""
    try:
        zin = zipfile.ZipFile(target)
    except (OSError, zipfile.BadZipFile) as exc:
        raise PatchError(f'无法打开工作簿（可能被 Excel 占用）: {exc}') from exc
    with zin:
        infos = zin.infolist()
        parts: dict[str, bytes] = {info.filename: zin.read(info.filename) for info in infos}

    for required in (WORKBOOK, WORKBOOK_RELS, CONTENT_TYPES, 'xl/styles.xml'):
        if required not in parts:
            raise PatchError(f'工作簿缺少必要部件: {required}')

    template_sheet, template_styles = _build_template(sheet_name, rows, write_sheet)
    styles, style_map = _merge_styles(parts['xl/styles.xml'].decode('utf-8'), template_styles)
    new_sheet_xml = _remap_sheet(template_sheet, style_map).encode('utf-8')

    workbook = parts[WORKBOOK].decode('utf-8')
    rels = parts[WORKBOOK_RELS].decode('utf-8')
    content_types = parts[CONTENT_TYPES].decode('utf-8')

    # 找同名旧 sheet（覆盖时为 账面毛利），记下其部件与关系，后面一并移除
    sheet_tags = re.findall(r'<sheet\b[^>]*?/>', workbook)
    old_part = None
    for tag in sheet_tags:
        if _attr(tag, 'name') == sheet_name:
            old_rid = _attr(tag, 'r:id')
            rel_tag = next((r for r in re.findall(r'<Relationship\b[^>]*?/>', rels)
                            if _attr(r, 'Id') == old_rid), None)
            if rel_tag and _attr(rel_tag, 'Target'):
                old_part = _rels_of(parts, _attr(rel_tag, 'Target'))
            workbook = workbook.replace(tag, '')
            if old_rid:
                rels = re.sub(rf'<Relationship\b[^>]*\bId="{re.escape(old_rid)}"[^>]*/>', '', rels)

    numbers = [int(m.group(1)) for name in parts
               if (m := re.fullmatch(r'xl/worksheets/sheet(\d+)\.xml', name))]
    new_part = f'xl/worksheets/sheet{max(numbers + [0]) + 1}.xml'

    existing_ids = [int(x) for x in re.findall(r'\bId="rId(\d+)"', rels)]
    new_rid = f'rId{max(existing_ids + [0]) + 1}'
    next_sheet_id = max([int(_attr(t, 'sheetId') or 0) for t in sheet_tags] + [0]) + 1

    # 新 sheet 追加到 workbook.xml 的 </sheets> 前
    escaped_name = sheet_name.replace('&', '&amp;').replace('"', '&quot;')
    new_sheet_tag = f'<sheet name="{escaped_name}" sheetId="{next_sheet_id}" r:id="{new_rid}"/>'
    close_sheets = workbook.find('</sheets>')
    if close_sheets == -1:
        raise PatchError('workbook.xml 缺少 sheets 节点')
    workbook = workbook[:close_sheets] + new_sheet_tag + workbook[close_sheets:]
    rels = rels.replace('</Relationships>',
                        f'<Relationship Id="{new_rid}" Type="{WS_REL_TYPE}" Target="worksheets/{posixpath.basename(new_part)}"/>'
                        '</Relationships>')
    content_types = content_types.replace('</Types>',
                                          f'<Override PartName="/{new_part}" ContentType="{WS_CONTENT_TYPE}"/></Types>')

    # 覆盖时删掉旧 sheet 部件、其 rels 与 Content_Types 登记
    if old_part and old_part != new_part:
        parts.pop(old_part, None)
        parts.pop(posixpath.join(posixpath.dirname(old_part), '_rels',
                                 posixpath.basename(old_part) + '.rels'), None)
        content_types = re.sub(rf'<Override PartName="/{re.escape(old_part)}"[^>]*/>', '', content_types)

    # calcChain 里可能引用被删的 sheet / 旧行号，删掉让 Excel 重建
    if CALC_PART in parts:
        parts.pop(CALC_PART, None)
        rels = re.sub(r'<Relationship\b[^>]*\bType="[^"]*/calcChain"[^>]*/>', '', rels)
        content_types = re.sub(r'<Override PartName="/xl/calcChain\.xml"[^>]*/>', '', content_types)

    parts[WORKBOOK] = workbook.encode('utf-8')
    parts[WORKBOOK_RELS] = rels.encode('utf-8')
    parts[CONTENT_TYPES] = content_types.encode('utf-8')
    parts['xl/styles.xml'] = styles.encode('utf-8')
    parts[new_part] = new_sheet_xml

    names = [info.filename for info in infos if info.filename in parts]
    if new_part not in names:
        names.append(new_part)
    destination.parent.mkdir(parents=True, exist_ok=True)
    try:
        with zipfile.ZipFile(destination, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
            for name in names:
                zout.writestr(name, parts[name])
    except OSError:
        destination.unlink(missing_ok=True)
        raise
