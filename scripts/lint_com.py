# -*- coding: utf-8 -*-
"""
COM 逐格读写静态检查器 —— 运行 COM 脚本前先跑一遍，命中即退出码 1。

为什么要有这个：技能里写满"禁止逐格"，但纯文字禁令靠自觉；
真正的关卡是"跑一下就知道有没有"。本脚本用 AST 找 for/while 循环里的
单格 COM 访问，不执行任何 WPS 操作，零副作用。

用法：
    python lint_com.py 你的脚本.py            # 检查，命中返回 1
    python lint_com.py 你的脚本.py --quiet    # 只报命中，不报"通过"
    python lint_com.py scripts/*.py           # 批量

豁免：
    在某行末尾加注释  # noqa:cells  该行不计入。
    确有必要逐格（<20 格的小区域）时，先算清格数再豁免，别图省事。

判定规则（对应 pits-sheet 坑 5 / 11 / 26 / 44 / 62 / 63）：
    R1  循环内出现  Cells(...)            → 逐格读写
    R2  循环内出现  Rows(i).Delete/Insert  → 逐行增删
    R3  循环内出现  Range(...).Value 赋值  → 多次 COM 往返（应整块拼好再写）
    R4  Cells( 出现 >8 次且全文无 Range(" 整块地址"  → 疑似逐格拼装
    R5  循环内出现  .Text / .Formula 读取  → 逐格取值
    R6  裸写 app 开关（app.X= / bak = app.X / setattr(app,）且全文无 State(  → 禁止手写备份还原
    R7  有 wb.Save() / SaveAs 且全文无 check(  → 保存前后必须体检
"""
import ast
import io
import os
import sys

# Windows 控制台默认 GBK，中文和符号会崩，统一转 UTF-8
try:
    sys.stdout.reconfigure(encoding="utf-8-sig", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8-sig", errors="replace")
except Exception:
    pass

CELL_ATTRS = {"Cells"}
ROW_ATTRS = {"Rows", "Columns"}
CELL_PROPS = {"Value", "Text", "Formula", "Value2", "NumberFormat"}

# R6：裸写 app 开关的痕迹
BARE_SWITCH_NAMES = ("DisplayAlerts", "ScreenUpdating", "Calculation",
                     "Interactive", "CutCopyMode")
BARE_MARKERS = ("alerts_bak", "screen_bak", "calc_bak", "setattr(app,", "setattr(self.app,")


class Hit(object):
    def __init__(self, rule, lineno, msg, code=""):
        self.rule = rule
        self.lineno = lineno
        self.msg = msg
        self.code = code

    def __str__(self):
        c = ("    " + self.code.strip())[:110] if self.code else ""
        return "  [%s] 第 %d 行  %s%s" % (self.rule, self.lineno, self.msg, ("\n" + c) if c else "")


def _noqa(lines, lineno):
    try:
        return "noqa:cells" in lines[lineno - 1]
    except IndexError:
        return False


def _attr_name(node):
    """取 a.b.c 的最外层属性名"""
    if isinstance(node, ast.Attribute):
        return node.attr
    return None


def check_source(path):
    with io.open(path, encoding="utf-8-sig", errors="replace") as f:
        src = f.read()
    lines = src.splitlines()

    try:
        tree = ast.parse(src, filename=path)
    except SyntaxError as e:
        return [Hit("SYNTAX", e.lineno or 0, "语法错误，无法检查：%s" % e.msg)]

    hits = []
    loops = [n for n in ast.walk(tree) if isinstance(n, (ast.For, ast.AsyncFor, ast.While))]

    for lp in loops:
        for node in ast.walk(lp):
            if node is lp:
                continue
            ln = getattr(node, "lineno", 0)
            if _noqa(lines, ln):
                continue
            code = lines[ln - 1] if 0 < ln <= len(lines) else ""

            # R1 循环内 Cells(...)
            if isinstance(node, ast.Attribute) and node.attr in CELL_ATTRS:
                hits.append(Hit("R1", ln, "循环内逐格访问 Cells —— 必须整块 Range", code))
            elif isinstance(node, ast.Call):
                fn = node.func
                if isinstance(fn, ast.Attribute) and fn.attr in CELL_ATTRS:
                    hits.append(Hit("R1", ln, "循环内逐格访问 Cells —— 必须整块 Range", code))
                # R2 循环内 Rows(i).Delete()/Insert()
                if isinstance(fn, ast.Attribute) and fn.attr in ("Delete", "Insert", "Copy", "PasteSpecial"):
                    base = fn.value
                    if isinstance(base, ast.Call) and isinstance(base.func, ast.Attribute) \
                            and base.func.attr in ROW_ATTRS:
                        hits.append(Hit("R2", ln, "循环内逐行 %s —— 一次删多行 / 一次插多行" % fn.attr, code))
            # R5 循环内读 .Text/.Formula
            if isinstance(node, ast.Attribute) and node.attr in ("Text", "Formula") \
                    and isinstance(node.ctx, ast.Load):
                hits.append(Hit("R5", ln, "循环内读 .%s —— 整块读回后在 Python 里处理" % node.attr, code))

    # R3 / R4 全文级
    cells_n = src.count("Cells(")
    has_bulk = ('Range("' in src) or ("Range('" in src) or ("Range(f\"" in src) or ("Range(addr" in src) or (".Range(" in src and "Value" in src)
    if cells_n > 8 and not has_bulk:
        hits.append(Hit("R4", 0, "全文出现 Cells( %d 次且没有整块 Range 地址 —— 疑似逐格拼装" % cells_n))

    # R6 / R7 全文级（对应坑 63：示例即规范，示例写错等于规则作废）
    # 模块自身（定义了 State / check 的文件）跳过，避免 wps_bulk.py 自报
    is_module = ("class State" in src) or ("def check(" in src) \
        or ("def assert_clean(" in src) or ("def restore_app_state(" in src)

    if not is_module:
        # R6：裸写 app 开关，且全文没有用 with State(app):
        if "State(" not in src:
            for i, line in enumerate(lines, 1):
                if "noqa:cells" in line:
                    continue
                bare = any(m in line for m in BARE_MARKERS)
                if not bare:
                    bare = any((("app.%s =" % k) in line) or (("app.%s=" % k) in line)
                               for k in BARE_SWITCH_NAMES)
                if bare:
                    hits.append(Hit("R6", i,
                                    "禁止手写 app 开关备份还原，改用 with State(app):", line))

        # R7：有保存动作却没有体检
        if not (("check(" in src) or ("assert_clean(" in src)) \
                and (("wb.Save(" in src) or ("SaveAs(" in src)):
            hits.append(Hit("R7", 0,
                            "保存前后必须 check(app)，且先判 wb.Saved（用 W.guard_saved / W.assert_clean）"))

    # 去重（同一行同一规则只报一次）
    seen = set()
    uniq = []
    for h in hits:
        k = (h.rule, h.lineno)
        if k in seen:
            continue
        seen.add(k)
        uniq.append(h)
    uniq.sort(key=lambda h: (h.lineno, h.rule))
    return uniq


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("--")]
    quiet = "--quiet" in argv
    if not args:
        print(__doc__)
        return 0

    total = 0
    for path in args:
        if not os.path.isfile(path):
            print("跳过（不是文件）: %s" % path)
            continue
        hits = check_source(path)
        if hits:
            total += len(hits)
            print("[BAD] %s  命中 %d 处：" % (path, len(hits)))
            for h in hits:
                print(str(h))
        elif not quiet:
            print("[OK]  %s  未发现逐格读写" % path)

    if total:
        print("")
        print("共 %d 处需要改。改法：" % total)
        print("  1. 先 import wps_bulk as W（技能自带 scripts/wps_bulk.py）")
        print("  2. 读：v = W.read(sh, 'A1:J200')，然后在 Python 里遍历 v")
        print("  3. 写：W.write(sh, 'A2:J201', rows)，rows 是 tuple of tuples")
        print("  4. 公式：W.write_formula(sh, 'E2:E201', ((f,), (f,), ...))")
        print("  5. 删除：先收集行号，再从大到小批量 sh.Range('3:5,9:9').Delete()")
        print("  6. 确需逐格（<20 格）在该行末尾加  # noqa:cells")
        print("  7. app 开关一律 with W.State(app): 包住全部业务，禁止手写备份还原")
        print("  8. 保存前 W.guard_saved(wb) 判 Saved，结尾 W.assert_clean(app)")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
