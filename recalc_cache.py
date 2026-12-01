# -*- coding: utf-8 -*-
"""Пересчитывает формулы книги и записывает кэшированные значения в XML,
чтобы суммы были видны сразу при открытии в любом просмотрщике."""
import re
import shutil
import tempfile
import zipfile
import os

import openpyxl
from lxml import etree
from openpyxl.utils import range_boundaries, get_column_letter

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def col_idx(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


class Evaluator:
    def __init__(self, ws):
        self.ws = ws
        self.cache = {}
        self.stack = set()

    def val(self, ref):
        ref = ref.replace("$", "")
        if ref in self.cache:
            return self.cache[ref]
        if ref in self.stack:
            raise RuntimeError("cycle " + ref)
        self.stack.add(ref)
        raw = self.ws[ref].value
        if isinstance(raw, str) and raw.startswith("="):
            out = self.formula(raw[1:])
        else:
            out = raw if raw is not None else 0
        self.stack.discard(ref)
        self.cache[ref] = out
        return out

    def rng(self, a, b):
        c1, r1, c2, r2 = range_boundaries(f"{a}:{b}")
        out = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                v = self.val(f"{get_column_letter(c)}{r}")
                if isinstance(v, (int, float)):
                    out.append(v)
        return out

    def formula(self, f):
        # прячем строковые литералы
        strings = []

        def stash(m):
            strings.append(m.group(1))
            return f"__S{len(strings)-1}__"

        f = re.sub(r'"([^"]*)"', stash, f)

        def sumfn(m):
            a, b = m.group(1).replace("$", ""), m.group(2).replace("$", "")
            return repr(float(sum(self.rng(a, b))))

        f = re.sub(r"SUM\(([A-Z]+\d+):([A-Z]+\d+)\)", sumfn, f)
        f = re.sub(r"\bMIN\(", "_min(", f)
        f = re.sub(r"\bMAX\(", "_max(", f)
        f = re.sub(r"\bIF\(", "_if(", f)

        def refs(m):
            v = self.val(m.group(1))
            if isinstance(v, str):
                strings.append(v)
                return f"__S{len(strings)-1}__"
            return repr(float(v))

        f = re.sub(r"(?<![A-Z_])(\$?[A-Z]{1,2}\$?\d+)(?![A-Z(])", refs, f)
        f = re.sub(r"__S(\d+)__", lambda m: repr(strings[int(m.group(1))]), f)
        f = f.replace("<>", "!=")
        f = re.sub(r"(?<![<>=!])=(?!=)", "==", f)

        env = {
            "_min": lambda *a: min(a),
            "_max": lambda *a: max(a),
            "_if": lambda c, a, b: a if c else b,
        }
        out = eval(f, {"__builtins__": {}}, env)
        if isinstance(out, str):
            return out
        return float(out)


def recalc(ws):
    ev = Evaluator(ws)
    values = {}
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                values[c.coordinate] = ev.val(c.coordinate)
    return values


def main(path, out=None):
    wb = openpyxl.load_workbook(path)
    per_sheet = {}
    for idx, ws in enumerate(wb.worksheets, start=1):
        per_sheet[idx] = (ws.title, recalc(ws))

    tmp = tempfile.mkdtemp()
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        z.extractall(tmp)

    for idx, (title, values) in per_sheet.items():
        fname = os.path.join(tmp, "xl", "worksheets", f"sheet{idx}.xml")
        if not os.path.exists(fname):
            continue
        tree = etree.parse(fname)
        root = tree.getroot()
        for c in root.iter(f"{{{NS}}}c"):
            f = c.find(f"{{{NS}}}f")
            if f is None:
                continue
            ref = c.get("r")
            if ref not in values:
                continue
            v = values[ref]
            for old in c.findall(f"{{{NS}}}v"):
                c.remove(old)
            ve = etree.SubElement(c, f"{{{NS}}}v")
            if isinstance(v, str):
                c.set("t", "str")
                ve.text = v
            else:
                if "t" in c.attrib:
                    del c.attrib["t"]
                ve.text = repr(round(float(v), 6)) if abs(v - round(v)) > 1e-9 else str(int(round(v)))
        tree.write(fname, xml_declaration=True, encoding="UTF-8", standalone=True)

    out = out or path
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name in names:
            z.write(os.path.join(tmp, name), name)
    shutil.rmtree(tmp)
    print("cached values written:", sum(len(v) for _, v in per_sheet.values()), "cells")


if __name__ == "__main__":
    main("Расчёт_иностранный_сотрудник_Индия_2026.xlsx")
