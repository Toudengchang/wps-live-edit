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
    在某行末尾加注释  # noqa:cells  该行不计入（R1~R5 有效）。
    R6 / R7 是硬失败，不给豁免。
    确有必要逐格（<20 格的小区域）时，先算清格数再豁免，别图省事。

判定规则（对应 pits-sheet 坑 5 / 11 / 26 / 44 / 62 / 63 / 68）：
    R1  循环内出现  Cells(...)                    → 逐格读写
    R2  循环内出现  Rows(i).Delete/Insert/Copy    → 逐行增删
    R3  循环内  Range(...).Value/Value2/Formula =  → 逐格写，应整块拼好再写
    R4  Cells( 出现 >8 次且全文无整块 Range 地址   → 疑似逐格拼装
    R5  循环内读 .Text / .Formula（PPT 文本链除外） → 逐格取值
    R6  手写 app 开关：State 块**外**裸写是漏还原、块**内**重复手写是白干，
        两种都命中（bak = app.X / app.X = / setattr(app, "X", )）
        要手动计算请用 with State(app, manual_calc=True)（坑 68）
    R7  有 Save()/SaveAs()/SaveAs2() 调用却没有任何 check(app)/assert_clean(app)
        调用（写在注释或字符串里不算）
    R8  win32com 返回值是 Python str，却写成 .NET 方法：.Split( .Trim( .Substring(
        .ToUpper( 等 → AttributeError，且常被外层 except 吞掉变成"整批静默失败"
    W2  【提示级，不失败】NumberFormat 与 write/write_text（或逐值 Value =）同现
        → 先确认是否真有必要逐值写；源表已有正确值一律 copy_paste_values（坑 84）

本工具为本地开发自检，只读取 .py/.pyw 源码做 AST 静态检查，不联网、不写入、
不执行被检查代码；入参先 os.path.realpath 规范化，非 .py/.pyw 一律拒绝。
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

# R6：app 级开关
BARE_SWITCH_NAMES = ("DisplayAlerts", "ScreenUpdating", "Calculation",
                     "Interactive", "CutCopyMode")

SAVE_CALLS = {"Save", "SaveAs", "SaveAs2"}
CHECK_CALLS = {"check", "assert_clean"}

# R8：.NET / VBA 风格方法名，Python str 上没有，COM 返回的又已经是 Python str（坑 82）。
# 注意不列 Replace —— WPS 的 Range.Replace(...) 是真实 API，不能误杀。
DOTNET_METHODS = {"Split", "Trim", "TrimStart", "TrimEnd", "Substring",
                  "ToUpper", "ToLower", "ToCharArray", "PadLeft", "PadRight",
                  "StartsWith", "EndsWith", "IndexOfAny"}


class Hit(object):
    def __init__(self, rule, lineno, msg, code=""):
        self.rule = rule
        self.warn = rule.startswith("W")      # W* = 提示级，只提醒、不影响退出码
        self.lineno = lineno
        self.msg = msg
        self.code = code

    def __str__(self):
        c = ("    " + self.code.strip())[:110] if self.code else ""
        pos = ("第 %d 行" % self.lineno) if self.lineno > 0 else "全文"
        return "  [%s] %s  %s%s" % (self.rule, pos, self.msg, ("\n" + c) if c else "")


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


def _in_ppt_text_chain(node):
    """a.TextFrame.TextRange.Text 这类 PPT 文本链，不属于逐格取值。
    PPT 没有整块文本接口，逐个 Shape 读是唯一合法写法（pits-ppt），不能报 R5。"""
    cur = node
    while isinstance(cur, ast.Attribute):
        if cur.attr in ("TextRange", "TextFrame"):
            return True
        cur = cur.value
    return False


def _is_app_switch(node):
    """app.<switch> 或 self.app.<switch>"""
    if not isinstance(node, ast.Attribute) or node.attr not in BARE_SWITCH_NAMES:
        return False
    v = node.value
    if isinstance(v, ast.Name) and v.id == "app":
        return True
    if isinstance(v, ast.Attribute) and v.attr == "app":
        return True
    return False


def _state_block_lines(tree):
    """返回被 with State(...) 覆盖的行号集合（含 with 行与整个块体）。
    State 块内本来就由同一套还原机制管辖，块内写开关不算绕过。"""
    covered = set()
    for n in ast.walk(tree):
        if not isinstance(n, ast.With):
            continue
        is_state = False
        for it in n.items:
            ce = it.context_expr
            if not isinstance(ce, ast.Call):
                continue
            f = ce.func
            if (isinstance(f, ast.Name) and f.id == "State") or \
                    (isinstance(f, ast.Attribute) and f.attr == "State"):
                is_state = True
                break
        if is_state:
            lo = n.lineno
            hi = lo
            for x in ast.walk(n):
                hi = max(hi, getattr(x, "lineno", lo))
            covered.update(range(lo, hi + 1))
    return covered


def _call_names(tree):
    """收集所有被调用函数/方法的名字（AST 级，注释与字符串不算）"""
    names = set()
    for n in ast.walk(tree):
        if isinstance(n, ast.Call):
            f = n.func
            if isinstance(f, ast.Attribute):
                names.add(f.attr)
            elif isinstance(f, ast.Name):
                names.add(f.id)
    return names


def _first_line(tree, pred):
    """返回 AST 中第一个满足 pred 的节点行号（找不到返回 0）。
    全文级规则用它给出可定位的锚点，避免报「第 0 行」。"""
    best = 0
    for n in ast.walk(tree):
        if pred(n):
            ln = getattr(n, "lineno", 0)
            if ln and (best == 0 or ln < best):
                best = ln
    return best


def check_source(path):
    # 入参加固（2026-11-30 安全检测整改项 3）：路径规范化 + 后缀白名单。
    # 本工具只做本地静态检查，只读 .py/.pyw 源码，不联网、不写入、不执行被检查代码。
    path = os.path.realpath(path)
    if os.path.splitext(path)[1].lower() not in (".py", ".pyw"):
        raise ValueError("lint_com 只检查 .py / .pyw 脚本：%s" % path)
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

            # R3 循环内逐格写 Range(...).Value = ...
            if isinstance(node, (ast.Assign, ast.AugAssign)):
                targets = node.targets if isinstance(node, ast.Assign) else [node.target]
                for t in targets:
                    if isinstance(t, ast.Attribute) and t.attr in ("Value", "Value2", "Formula"):
                        v = t.value
                        if isinstance(v, ast.Call) and isinstance(v.func, ast.Attribute) \
                                and v.func.attr == "Range":
                            hits.append(Hit("R3", ln,
                                            "循环内逐格写 .%s = Range(...) —— 先在 Python 里拼成整块再写" % t.attr,
                                            code))

            # R5 循环内读 .Text/.Formula（PPT 文本链除外）
            if isinstance(node, ast.Attribute) and node.attr in ("Text", "Formula") \
                    and isinstance(node.ctx, ast.Load) and not _in_ppt_text_chain(node):
                hits.append(Hit("R5", ln, "循环内读 .%s —— 整块读回后在 Python 里处理" % node.attr, code))

    # R4 全文级：按 AST 统计，注释/字符串里的 Cells( 不算
    cells_n = sum(1 for n in ast.walk(tree)
                  if isinstance(n, ast.Attribute) and n.attr in CELL_ATTRS)
    has_bulk = ('Range("' in src) or ("Range('" in src) or ("Range(f\"" in src) or ("Range(addr" in src) or (".Range(" in src and "Value" in src)
    if cells_n > 8 and not has_bulk:
        first_cells = _first_line(tree, lambda n: isinstance(n, ast.Attribute) and n.attr in CELL_ATTRS)
        hits.append(Hit("R4", first_cells,
                        "全文出现 Cells( %d 次且没有整块 Range 地址 —— 疑似逐格拼装"
                        % cells_n, lines[first_cells - 1] if first_cells else ""))

    # R6 / R7（对应坑 63：示例即规范，示例写错等于规则作废）
    # 模块自身（定义了 State / check 的文件）跳过，避免 wps_bulk.py 自报
    is_module = ("class State" in src) or ("def check(" in src) \
        or ("def assert_clean(" in src) or ("def restore_app_state(" in src)

    if not is_module:
        held = _state_block_lines(tree)
        for node in ast.walk(tree):
            ln = getattr(node, "lineno", 0)
            code = lines[ln - 1] if 0 < ln <= len(lines) else ""

            # 手写备份：bak = app.<switch>（块内块外都不许，State 已经备好了）
            if isinstance(node, ast.Assign) and _is_app_switch(node.value):
                hits.append(Hit("R6", ln, "禁止手写 app 开关备份，改用 with State(app):", code))
                continue

            # 开关赋值：app.<switch> = ...（块外是漏还原，块内是重复手写）
            if isinstance(node, (ast.Assign, ast.AugAssign)):
                targets = node.targets if isinstance(node, ast.Assign) else [node.target]
                if any(_is_app_switch(t) for t in targets):
                    if ln in held:
                        hits.append(Hit("R6", ln,
                                        "State 块内又手写 app 开关 —— State 已负责还原，删掉；"
                                        "大批量要手动计算用 State(app, manual_calc=True)", code))
                    else:
                        hits.append(Hit("R6", ln,
                                        "State 块外裸写 app 开关 —— 改用 with State(app):", code))
                continue

            # setattr(app, "<switch>", ...)
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) \
                    and node.func.id == "setattr" and len(node.args) >= 2 \
                    and isinstance(node.args[0], ast.Name) and node.args[0].id == "app":
                a1 = node.args[1]
                if isinstance(a1, ast.Constant) and a1.value in BARE_SWITCH_NAMES:
                    hits.append(Hit("R6", ln, "禁止 setattr 手写 app 开关，改用 with State(app):", code))

        # R7：有保存动作却没有体检（AST 判定，注释里写 check( 不算）
        names = _call_names(tree)
        if (names & SAVE_CALLS) and not (names & CHECK_CALLS):
            save_ln = _first_line(
                tree, lambda n: isinstance(n, ast.Call) and _attr_name(n.func) in SAVE_CALLS)
            hits.append(Hit("R7", save_ln,
                            "有保存动作但没有任何 check(app)/assert_clean(app) 调用 —— "
                            "保存前后必须体检，且先判 wb.Saved（用 W.guard_saved / W.assert_clean）",
                            lines[save_ln - 1] if 0 < save_ln <= len(lines) else ""))

    # R8（坑 82）：.NET 方法名，全局扫，不受循环限制
    for node in ast.walk(tree):
        if isinstance(node, ast.Call) and _attr_name(node.func) in DOTNET_METHODS:
            ln = getattr(node, "lineno", 0)
            if _noqa(lines, ln):
                continue
            code = lines[ln - 1] if 0 < ln <= len(lines) else ""
            hits.append(Hit("R8", ln,
                            ".%s( 是 .NET 语法，win32com 返回的已是 Python str —— 用小写同名方法"
                            % _attr_name(node.func), code))

    # W2（坑 84，提示级）：NumberFormat 与逐值写入同现
    # 只做语法层共现判断，不判断业务意图；模块自身（实现 State/write_text 的文件）跳过
    if not is_module:
        has_nf = any(isinstance(n, ast.Attribute) and n.attr == "NumberFormat"
                     for n in ast.walk(tree))
        val_assign = False
        for n in ast.walk(tree):
            if isinstance(n, ast.Assign):
                for t in n.targets:
                    if isinstance(t, ast.Attribute) and t.attr in ("Value", "Value2"):
                        val_assign = True
        if has_nf and ((_call_names(tree) & {"write", "write_text"}) or val_assign):
            nf_ln = _first_line(
                tree, lambda n: isinstance(n, ast.Attribute) and n.attr == "NumberFormat")
            write_ln = _first_line(
                tree, lambda n: isinstance(n, ast.Call) and _attr_name(n.func) in ("write", "write_text")) \
                or _first_line(
                    tree, lambda n: isinstance(n, ast.Assign) and any(
                        isinstance(t, ast.Attribute) and t.attr in ("Value", "Value2")
                        for t in n.targets))
            anchor = nf_ln or write_ln
            hits.append(Hit("W2", anchor,
                            "NumberFormat 与逐值写入（第 %d 行）同现 —— 先确认是否必须逐值写；"
                            "源表已有正确值时优先 copy_paste_values，不要顺手设格式（坑 84）"
                            % write_ln,
                            lines[anchor - 1] if 0 < anchor <= len(lines) else ""))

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
        full = os.path.realpath(path)
        if not os.path.isfile(full):
            print("跳过（不是文件）: %s" % path)
            continue
        if os.path.splitext(full)[1].lower() not in (".py", ".pyw"):
            print("跳过（只检查 Python 脚本）: %s" % path)
            continue
        hits = check_source(full)
        bad = [h for h in hits if not h.warn]
        warns = [h for h in hits if h.warn]
        if bad:
            total += len(bad)
            print("[BAD] %s  命中 %d 处：" % (path, len(bad)))
            for h in bad:
                print(str(h))
        elif not quiet:
            print("[OK]  %s  未发现逐格读写" % path)
        if warns:
            print("[WARN] %s  提示 %d 处（不影响退出码）：" % (path, len(warns)))
            for h in warns:
                print(str(h))

    if total:
        print("")
        print("共 %d 处需要改。改法：" % total)
        print("  1. 先 import wps_bulk as W（技能自带 scripts/wps_bulk.py）")
        print("  2. 读：v = W.read(sh, 'A1:J200')，然后在 Python 里遍历 v")
        print("  3. 写：W.write(sh, 'A2:J201', rows)，rows 是 tuple of tuples")
        print("  4. 公式：W.write_formula(sh, 'E2:E201', ((f,), (f,), ...))")
        print("  5. 删除：先收集行号，再从大到小批量 sh.Range('3:5,9:9').Delete()")
        print("  6. 确需逐格（<20 格）在该行末尾加  # noqa:cells（R6/R7 不给豁免）")
        print("  7. app 开关一律 with W.State(app): 包住全部业务；大批量写入用 State(app, manual_calc=True)")
        print("  8. 保存前 W.guard_saved(wb) 判 Saved，结尾 W.assert_clean(app)")
        print("  9. 字符串取段一律用小写：addr.split(':')，不是 addr.Split(':')（坑 82）")
        print(" 10. NumberFormat 只在必须逐值写入时用；源表已有正确值走 copy_paste_values（坑 84 / W2）")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
