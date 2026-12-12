"""
Excel（.xlsx）の読み書き。Python の標準機能（zipfile と正規表現）だけで行う。

- 読み込み：指定したシートの表（1 行目が見出し）を、セルの文字とリンク先つきで読む。
- 書き込み：指定したセルに文字を入れた「コピー」を作る。元のファイルは変えない。
  書式・色・リンク・ほかのシートはそのまま残すため、シートの XML の該当セルだけを書きかえる。
"""
from __future__ import annotations

import copy
import re
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


class XlsxError(Exception):
    """利用者に見せる日本語のエラー"""


# ------------------------------------------------------------------ セル番地


def col_to_index(col: str) -> int:
    """'A' → 1, 'Z' → 26, 'AA' → 27"""
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def index_to_col(i: int) -> str:
    s = ""
    while i > 0:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def split_ref(ref: str) -> tuple[str, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    if not m:
        raise XlsxError(f"セル番地が正しくありません: {ref}")
    return m.group(1), int(m.group(2))


# ------------------------------------------------------------------ 読み込み


def _sheet_path(z: zipfile.ZipFile, sheet_name: str) -> str:
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rid = None
    names = []
    for s in wb.iter(f"{{{NS_MAIN}}}sheet"):
        names.append(s.get("name"))
        if s.get("name") == sheet_name:
            rid = s.get(f"{{{NS_REL}}}id")
    if rid is None:
        raise XlsxError(f"「{sheet_name}」というシートが見つかりません（あるシート：{'、'.join(n for n in names if n)}）")
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    for r in rels.iter(f"{{{NS_PKG_REL}}}Relationship"):
        if r.get("Id") == rid:
            target = r.get("Target") or ""
            target = target.lstrip("/")
            return target if target.startswith("xl/") else "xl/" + target
    raise XlsxError(f"「{sheet_name}」シートの中身が見つかりません")


def _shared_strings(z: zipfile.ZipFile) -> list[str]:
    try:
        data = z.read("xl/sharedStrings.xml")
    except KeyError:
        return []
    root = ET.fromstring(data)
    out = []
    for si in root.iter(f"{{{NS_MAIN}}}si"):
        # 書式つきの文字（<r><t>…</t></r> が複数）もつなげて 1 つの文字にする
        out.append("".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t")))
    return out


def _hyperlinks(z: zipfile.ZipFile, sheet_path: str, root: ET.Element) -> dict[str, str]:
    rels_path = re.sub(r"([^/]+)$", r"_rels/\1.rels", sheet_path)
    targets: dict[str, str] = {}
    try:
        rels = ET.fromstring(z.read(rels_path))
        for r in rels.iter(f"{{{NS_PKG_REL}}}Relationship"):
            targets[r.get("Id") or ""] = r.get("Target") or ""
    except KeyError:
        pass
    links: dict[str, str] = {}
    for h in root.iter(f"{{{NS_MAIN}}}hyperlink"):
        rid = h.get(f"{{{NS_REL}}}id")
        if rid and rid in targets:
            links[h.get("ref") or ""] = targets[rid]
    return links


def read_sheet(path: str, sheet_name: str) -> list[dict]:
    """
    シートを読む。戻り値は行ごとの dict：
    {"row": 行番号, "cells": {見出し: 文字}, "links": {見出し: リンク先}}
    1 行目を見出しとし、全部の列が空の行は飛ばす。
    """
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as e:
        raise XlsxError("Excel ファイル（.xlsx）として開けませんでした") from e
    with z:
        sp = _sheet_path(z, sheet_name)
        root = ET.fromstring(z.read(sp))
        ss = _shared_strings(z)
        links = _hyperlinks(z, sp, root)
    rows: dict[int, dict[str, str]] = {}
    for c in root.iter(f"{{{NS_MAIN}}}c"):
        ref = c.get("r") or ""
        col, r = split_ref(ref)
        t = c.get("t")
        text = ""
        if t == "inlineStr":
            text = "".join(x.text or "" for x in c.iter(f"{{{NS_MAIN}}}t"))
        else:
            v = c.find(f"{{{NS_MAIN}}}v")
            if v is not None and v.text is not None:
                if t == "s":
                    i = int(v.text)
                    text = ss[i] if 0 <= i < len(ss) else ""
                else:
                    text = v.text
        rows.setdefault(r, {})[col] = text
    if 1 not in rows:
        raise XlsxError(f"「{sheet_name}」シートの 1 行目（見出し）がありません")
    headers = {col: (name or "").strip() for col, name in rows[1].items()}
    out = []
    for r in sorted(k for k in rows if k > 1):
        cells = {headers[col]: v for col, v in rows[r].items() if headers.get(col)}
        if not any(v.strip() for v in cells.values()):
            continue
        row_links = {}
        for col, name in headers.items():
            if name and f"{col}{r}" in links:
                row_links[name] = links[f"{col}{r}"]
        out.append({"row": r, "cells": cells, "links": row_links})
    return out


def header_columns(path: str, sheet_name: str) -> dict[str, str]:
    """見出しの名前 → 列の記号（'A' など）"""
    with zipfile.ZipFile(path) as z:
        sp = _sheet_path(z, sheet_name)
        root = ET.fromstring(z.read(sp))
        ss = _shared_strings(z)
    out: dict[str, str] = {}
    for c in root.iter(f"{{{NS_MAIN}}}c"):
        col, r = split_ref(c.get("r") or "")
        if r != 1:
            continue
        v = c.find(f"{{{NS_MAIN}}}v")
        t = c.get("t")
        if t == "inlineStr":
            text = "".join(x.text or "" for x in c.iter(f"{{{NS_MAIN}}}t"))
        elif v is not None and v.text is not None:
            text = ss[int(v.text)] if t == "s" else v.text
        else:
            text = ""
        if text.strip():
            out[text.strip()] = col
    return out


# ------------------------------------------------------------------ 書き込み

_ROW_RE = r'<row\b[^>]*\br="{r}"[^>]*?(?:/>|>.*?</row>)'
_CELL_RE = re.compile(r'<c\b[^>]*\br="([A-Z]+)(\d+)"[^>]*?(?:/>|>.*?</c>)', re.S)


def _cell_xml(ref: str, style: str | None, text: str) -> str:
    s = f' s="{style}"' if style is not None else ""
    if text == "":
        return f'<c r="{ref}"{s}/>'
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def _set_cell(sheet_xml: str, ref: str, text: str) -> str:
    col, r = split_ref(ref)
    m = re.search(_ROW_RE.format(r=r), sheet_xml, re.S)
    if not m:
        raise XlsxError(f"{r} 行目が見つかりません")
    row = m.group(0)
    if row.endswith("/>") and not row.endswith("</row>"):
        # 中身の無い行：<row .../> → <row ...>セル</row>
        new_row = row[:-2] + ">" + _cell_xml(ref, None, text) + "</row>"
    else:
        cells = list(_CELL_RE.finditer(row))
        target = next((c for c in cells if c.group(1) == col and int(c.group(2)) == r), None)
        if target:
            sm = re.match(r'<c\b[^>]*\bs="(\d+)"', target.group(0))
            new_cell = _cell_xml(ref, sm.group(1) if sm else None, text)
            new_row = row[: target.start()] + new_cell + row[target.end():]
        else:
            # セルが無い：列の順番が合う位置に入れる
            idx = col_to_index(col)
            after = next((c for c in cells if col_to_index(c.group(1)) > idx), None)
            new_cell = _cell_xml(ref, None, text)
            if after:
                new_row = row[: after.start()] + new_cell + row[after.start():]
            else:
                end = row.rfind("</row>")
                new_row = row[:end] + new_cell + row[end:]
    return sheet_xml[: m.start()] + new_row + sheet_xml[m.end():]


def _set_links(sheet_xml: str, rels_xml: str, links: dict[str, str]) -> str:
    """シートのリンク（セル番地 → 新しいリンク先）を書きかえた rels を返す。今あるリンクだけを変える"""
    ids: dict[str, str] = {}
    for m in re.finditer(r"<hyperlink\b[^>]*>", sheet_xml):
        tag = m.group(0)
        ref = re.search(r'\bref="([A-Z]+\d+)"', tag)
        rid = re.search(r'\br:id="([^"]+)"', tag)
        if ref and rid:
            ids[ref.group(1)] = rid.group(1)
    for ref, url in links.items():
        rid = ids.get(ref)
        if not rid:
            continue
        pat = re.compile(r'(<Relationship\b[^>]*\bId="' + re.escape(rid) + r'"[^>]*\bTarget=")([^"]*)(")')
        if not pat.search(rels_xml):
            pat = re.compile(r'(<Relationship\b[^>]*\bTarget=")([^"]*)("[^>]*\bId="' + re.escape(rid) + r'")')
        rels_xml = pat.sub(lambda m: m.group(1) + escape(url, {'"': "&quot;"}) + m.group(3), rels_xml, count=1)
    return rels_xml


def write_cells(src: str, dst: str, edits: dict[str, dict[str, str]], links: dict[str, dict[str, str]] | None = None) -> int:
    """
    src のコピーを dst に作り、edits（シート名 → {セル番地: 文字}）を書き込む。書いたセルの数を返す。
    文字が空ならセルを空にする（書式はそのまま）。
    links（シート名 → {セル番地: リンク先}）があれば、そのセルの今あるリンクのリンク先を変える。
    """
    links = links or {}
    count = 0
    with zipfile.ZipFile(src) as zin:
        paths = {name: _sheet_path(zin, name) for name in set(edits) | set(links)}
        rels_of = {re.sub(r"([^/]+)$", r"_rels/\1.rels", p): name for name, p in paths.items()}
        # リンクの書きかえに使うシートの中身は先に読んでおく
        # （writestr は渡した ZipInfo の中身を書きかえるので、ループ中に読み直すと壊れた場所を読む）
        sheet_xmls = {name: zin.read(paths[name]).decode("utf-8") for name in links}
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                for name, path in paths.items():
                    if item.filename == path and edits.get(name):
                        xml = data.decode("utf-8")
                        for ref, text in edits[name].items():
                            xml = _set_cell(xml, ref, text)
                            count += 1
                        data = xml.encode("utf-8")
                name = rels_of.get(item.filename)
                if name and links.get(name):
                    data = _set_links(sheet_xmls[name], data.decode("utf-8"), links[name]).encode("utf-8")
                zout.writestr(copy.copy(item), data)
    # 書いたファイルが壊れていないか読み直して確かめる
    for name in edits:
        read_sheet(dst, name)
    return count
