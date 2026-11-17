# -*- coding: utf-8 -*-
"""
WPS 表格批量读写固定模块 —— 技能自带，写表格脚本时一律 import 本模块，
不要自己写 Cells 循环。

为什么有这个模块（pits-sheet）：
  坑 5   逐格写入会超时
  坑 11  逐格读同样慢
  坑 26  逐格写触发全表重算
  坑 44  COM 调用次数即瓶颈，禁止逐格读写；20 万格逐格跑 3~5 分钟
  坑 62  UsedRange 可能是整列（$A:$AF = 3355 万格），取值前必须 bounded()
  坑 64  数据条 BarFillType 在 WPS 里与 Excel 文档相反（0=实心），只能导 PNG 核验
  坑 65  属性全失 = 类型库缓存坏了，attach() 会自愈重建
  坑 66  单行多列 tuple 赋值会抛 DISP_E_EXCEPTION，write() 有降级链
  坑 67  展示前必须查隐藏行列，否则用户什么也看不到
  强制规则 A  app 级 5 开关必须备份-修改-还原

用法：
    import sys; sys.path.insert(0, r"<技能目录>\\scripts")
    import wps_bulk as W

    app = W.attach()                      # 挂载已开 WPS 表格，绝不 Dispatch / Quit
    with W.State(app):                    # 自动备份-改-还原 5 个开关
        wb = W.book(app, "台账")           # 按名关键字找工作簿
        sh = W.sheet(wb, "明细")           # 按名关键字找 sheet
        v  = W.read(sh, "A1:J100")         # 整块读，一次 COM 往返
        W.write(sh, "A2:J101", rows)        # 整块写，一次 COM 往返（失败自动降级并告警）
        addr, n0, n1 = W.bounded(sh)       # UsedRange 有界化
        print(W.scan(sh, addr))            # 扫 # 开头（#### 列宽 vs 真错误值）
    W.show(app, wb, sh, "A1:J20")          # 收尾切表 + 选中（显性展示，含隐藏列告警）
    print(W.check(app))                    # 收尾体检

约定：本模块内**任何**对外函数都只做一次 Range 级 COM 调用，绝不循环 Cells。
例外只有一处：write() 的兜底降级路径，已用 noqa 标注并限制格数上限。
"""
import time
import win32com.client as win32


# ---------- 挂载与定位 ----------

def _probe(app):
    """探针：Count 能读**不代表**对象可用（坑 65）。
    必须读一个具体工作簿的属性，才能区分"真的挂上了"和"类型信息丢了"。"""
    try:
        if app.Workbooks.Count <= 0:
            return True          # 一个簿都没开，无从探测，交给调用方判断
        app.Workbooks.Item(1).Name
        return True
    except Exception:
        return False


def attach(progid="ket.Application", heal=True):
    """挂载用户已开的 WPS 表格，绝不 Dispatch / Quit。
    正式版 et.Application，抢先版 ket.Application。

    heal=True：属性读不出来时自动重建 win32com 类型库缓存再挂一次（坑 65）。
    2026-11-13 现场：attach 成功、Windows.Count 正常，但 wb.Name 全部
    AttributeError('Item.Name')——是 gen_py 缓存坏了，不是 WPS 卡死。
    """
    app = win32.GetActiveObject(progid)
    if not heal or _probe(app):
        return app

    try:
        n_before = app.Windows.Count
    except Exception:
        n_before = None
    print("[wps_bulk] 挂上了但工作簿属性全读不出（疑似 gen_py 类型缓存损坏，坑 65），"
          "改用 EnsureDispatch 重建缓存后重挂一次")
    try:
        import win32com.client.gencache as gencache
        app2 = gencache.EnsureDispatch(progid)
    except Exception as e:
        raise RuntimeError("挂载后属性全失，且重建类型缓存失败：%s" % e)
    if not _probe(app2):
        raise RuntimeError("重建类型缓存后仍读不到工作簿属性：确认 WPS 里确实开着工作簿，"
                           "或重启 WPS 后重试")
    try:
        n_after = app2.Windows.Count
        if n_before is not None and n_after != n_before:
            print("[wps_bulk] 注意：重建后工作簿数由 %d 变成 %d，可能挂到了另一个实例，"
                  "操作前先核对 app.Workbooks 清单" % (n_before, n_after))
    except Exception:
        pass
    return app2


def nm(s):
    """名称归一化：去不换行空格、全角空格、首尾空白"""
    return (s or "").replace("\xa0", " ").replace("\u3000", " ").strip()


def book(app, keyword):
    """按名称关键字找已打开工作簿（判空用，找不到抛错而不是返回 None）"""
    for i in range(1, app.Workbooks.Count + 1):
        wb = app.Workbooks.Item(i)
        if keyword in nm(wb.Name):
            return wb
    raise RuntimeError("未找到工作簿: %s" % keyword)


def sheet(wb, keyword):
    """按名称关键字找 sheet（COM 中文名可能乱码，故用包含匹配；
    注意 Sheets.Item 是按当前活动簿取，跨簿时先 Activate 目标簿，见坑 55）"""
    for i in range(1, wb.Sheets.Count + 1):
        sh = wb.Sheets.Item(i)
        if keyword in nm(sh.Name):
            return sh
    raise RuntimeError("未找到 sheet: %s" % keyword)


# ---------- 整块读写（坑 5 / 11 / 26 / 44） ----------

def read(sh, addr):
    """整块读回 tuple of tuples，一次 COM 往返。
    addr 可以是 'A1:J100' 这种地址串，也可以传有界地址。"""
    v = sh.Range(addr).Value
    if not isinstance(v, tuple):
        return ((v,),)
    return tuple((row if isinstance(row, tuple) else (row,)) for row in v)


def write(sh, addr, rows, allow_degrade=True, max_degrade_cells=200):
    """整块写入，rows 必须是 tuple of tuples（list 会报错，逐格会超时）。

    坑 66：WPS 对 Range.Value 赋 tuple 的形状推断不稳，**单行多列最容易翻车**
    （`Range('E16:F16').Value = ((29, 0.3152),)` 抛 DISP_E_EXCEPTION），
    多行多列反而正常。所以这里带降级链：整块 → 按行 → 按格。
    降级会打印告警并受格数上限保护，超上限直接抛错，不许悄悄退化成逐格。

    返回 'bulk' / 'row' / 'cell'，调用方看到非 'bulk' 就应该回读核对。
    """
    rows = tuple(tuple(r) for r in rows)
    rng = sh.Range(addr)
    try:
        rng.Value = rows
        return "bulk"
    except Exception as e:
        if not allow_degrade:
            raise
        cells = sum(len(r) for r in rows)
        if cells > max_degrade_cells:
            raise RuntimeError("整块写入 %s 失败，降级要写 %d 格（上限 %d），拒绝降级：%s"
                               % (addr, cells, max_degrade_cells, e))
        print("[wps_bulk] 整块写 %s 失败（%s），降级写入 %d 格 —— 属兜底路径，"
              "写后必须回读核对" % (addr, e, cells))

    mode = "row"
    for i, row in enumerate(rows):
        line = rng.Rows(i + 1)               # 单行 Range，不触发逐格红线
        try:
            line.Value = (tuple(row),)
            continue
        except Exception:
            pass
        mode = "cell"
        for j, v in enumerate(row):
            line.Cells(1, j + 1).Value = v   # noqa:cells 仅兜底逐格，已被 max_degrade_cells 限死
    return mode


def write_formula(sh, addr, formulas):
    """整块写公式。formulas 为 tuple of tuples，如 ((f"=A2&B2",), (f"=A3&B3",))
    公式超过 20 格一律走这里，不要 for 循环逐格写（坑 5 / 26）。"""
    formulas = tuple(tuple(f) for f in formulas)
    sh.Range(addr).Formula = formulas


def copy_values(src_sh, src_addr, dst_addr, dst_sh=None):
    """值粘贴（xlPasteValues = -4163），保留目标格式。
    注意：跨会话/跨进程粘贴会贴空（坑 40），必须同一个 WPS 会话内。"""
    dst_sh = dst_sh or src_sh
    src = src_sh.Range(src_addr)
    src.Copy()
    dst = dst_sh.Range(dst_addr)
    dst.PasteSpecial(-4163)
    try:
        src_sh.Application.CutCopyMode = False
    except Exception:
        pass


def unmerge_write_merge(sh, addr, rows, merges):
    """拆合并 → 写值 → 按 merges 列表恢复合并（如 ['A2:J2', 'A3:J3']）"""
    rng = sh.Range(addr)
    rng.UnMerge()
    write(sh, addr, rows)
    for m in merges:
        sh.Range(m).Merge()


# ---------- 条件格式：数据条（坑 64） ----------

def databar_solid(sh, addr, axis_none=True):
    """把 addr 范围内所有数据条条件格式改成**实心纯色**进度条。

    坑 64：WPS 里 BarFillType 与 Excel 文档**相反**——
      0 = 实心 Solid（WPS）     1 = 渐变 Gradient（WPS）
    而 Excel 文档写的是 0=Gradient / 1=Solid。按文档设 1 会变成渐变。
    axis_none=True 时把 AxisPosition 设成 2（xlDataBarAxisNone），
    数据条才从左侧起画成进度条形态，否则中间会有一条轴。

    **回读值不能当效果证据**：设完必须 `export_png` 导图肉眼看。
    返回命中的数据条条件格式个数。
    """
    n = 0
    try:
        fcs = sh.Range(addr).FormatConditions
        cnt = fcs.Count
    except Exception:
        return 0
    for i in range(1, cnt + 1):
        try:
            fc = fcs.Item(i)
            if fc.Type == 4:                 # xlDataBar
                fc.BarFillType = 0           # WPS：0 = 实心
                if axis_none:
                    fc.AxisPosition = 2      # xlDataBarAxisNone
                n += 1
        except Exception:
            continue
    return n


def export_png(sh, addr, png_path, width=620, height=470):
    """把区域导成 PNG，供肉眼核验（数据条实心/渐变、字体溢出这类只能看图）。

    坑 64 的可复用核验片段：WPS 支持 CopyPicture + Chart.Export。
    临时图表对象用完必须删，所以放在 finally 里——不删会在用户表上留一个空图表。
    """
    sh.Range(addr).CopyPicture(1, 2)         # Appearance=xlScreen(1), Format=xlBitmap(2)
    co = sh.ChartObjects().Add(500, 500, width, height)
    try:
        co.Chart.Paste()
        co.Chart.Export(png_path, "PNG")
    finally:
        try:
            co.Delete()
        except Exception:
            pass
    return png_path


# ---------- 检查（坑 37 / 61 / 62） ----------

def bounded(sh, max_rows=3000):
    """
    返回有界扫描地址。UsedRange 可能是整列（如 $A:$AF = 3355 万格），
    直接 .Value 会取回海量 None，实测单次调用就拖到 20 秒以上（坑 62）。
    返回 (address, 原始行数, 截断后行数)。
    """
    ur = sh.UsedRange
    r1, c1 = ur.Row, ur.Column
    n, nc = ur.Rows.Count, ur.Columns.Count
    n2 = min(n, max_rows)
    rng = sh.Range(sh.Cells(r1, c1), sh.Cells(r1 + n2 - 1, c1 + nc - 1))
    return rng.Address, n, n2


def scan(sh, addr=None, max_report=12, max_rows=3000):
    """整块扫 # 开头：区分列宽 #### 与真错误值。一次 COM 往返。
    addr 为 None 时用 UsedRange，但自动截断到 max_rows 行。
    返回 (计数 dict, 前若干命中 [(行, 列, 值)], 截断说明)。
    注意：判错用 .Text 更可靠（.Value 返回整数错误码，见坑 37）；
    本函数读的是 .Value，够用于"有没有 # 开头的异常"，精确判错另取 .Text。"""
    from collections import Counter
    if addr is None:
        addr, n0, n2 = bounded(sh, max_rows)
        addr_note = "（UsedRange %d 行，仅扫前 %d 行）" % (n0, n2) if n0 > n2 else ""
    else:
        addr_note = ""
    c = Counter()
    hits = []
    for i, row in enumerate(read(sh, addr)):
        for j, x in enumerate(row):
            if isinstance(x, str) and x.startswith("#"):
                key = "####(列宽)" if set(x) == {"#"} else x
                c[key] += 1
                if len(hits) < max_report:
                    hits.append((i + 1, j + 1, x))
    return dict(c), hits, addr_note


def diff(a, b, label_a="A", label_b="B", tol=1e-9):
    """两块 tuple 逐格比对（纯 Python，不碰 COM），返回 [(行, 列, a, b), ...]"""
    out = []
    for i in range(max(len(a), len(b))):
        ra = a[i] if i < len(a) else ()
        rb = b[i] if i < len(b) else ()
        for j in range(max(len(ra), len(rb))):
            va = ra[j] if j < len(ra) else None
            vb = rb[j] if j < len(rb) else None
            if isinstance(va, float) and isinstance(vb, (int, float)):
                if abs(va - vb) <= tol:
                    continue
            elif va == vb:
                continue
            out.append((i + 1, j + 1, va, vb))
    return out


# ---------- 显示状态（坑 67） ----------

def _col_letter(n):
    """1 -> A, 27 -> AA"""
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def hidden_axes(sh, addr, max_scan=300):
    """返回 (隐藏列字母列表, 隐藏行号列表)。addr 可为 'AD11:AM11' 这类区域。

    坑 67：COM 读值不分显示状态——隐藏列的值照样读得到，你据此报完数据、
    再 Select 给用户看，用户屏幕上什么也看不到（2026-11-13 现场：AD..AM 十列
    Hidden=True、ColumnWidth=0）。**给用户展示前必须先查这个。**
    区域超过 max_scan 行/列时只扫前 max_scan 个，避免上千次 COM 调用。
    """
    rng = sh.Range(addr)
    cols, rows = [], []
    try:
        nc = min(rng.Columns.Count, max_scan)
        c0 = rng.Column
        for j in range(1, nc + 1):
            try:
                c = rng.Columns(j)
                if c.Hidden or c.ColumnWidth == 0:
                    cols.append(_col_letter(c0 + j - 1))
            except Exception:
                pass
    except Exception:
        pass
    try:
        nr = min(rng.Rows.Count, max_scan)
        r0 = rng.Row
        for i in range(1, nr + 1):
            try:
                r = rng.Rows(i)
                if r.Hidden or r.RowHeight == 0:
                    rows.append(r0 + i - 1)
            except Exception:
                pass
    except Exception:
        pass
    return cols, rows


# ---------- app 状态（强制规则 A） ----------

class State(object):
    """with W.State(app): 自动备份-修改-finally 还原 5 个开关。

    **所有脚本一律用它，禁止手写 `bak = app.DisplayAlerts` 一类备份还原。**
    手写版只要中途抛异常，还原那行就永远执行不到——2026-11-10 事故就是这么来的
    （`DisplayAlerts` 永久留 False，用户关表格不再提示保存）。

    PPT 兼容：PPT 的 app 上只有 DisplayAlerts，其余属性不存在，
    这里全部走 hasattr / try 容错，不会因为照抄表格代码一路抛异常（坑 46）。
    """

    PROPS = ("DisplayAlerts", "ScreenUpdating", "Interactive", "Calculation", "CutCopyMode")
    SET_ON_ENTER = dict(DisplayAlerts=False, ScreenUpdating=True, Interactive=True,
                        Calculation=-4105, CutCopyMode=False)

    def __init__(self, app):
        self.app = app
        self.bak = {}

    def __enter__(self):
        a = self.app
        # 先备份全部存在且读得出来的开关（备份必须在修改之前）
        for k in self.PROPS:
            if hasattr(a, k):
                try:
                    self.bak[k] = getattr(a, k)
                except Exception:
                    pass
        # 再修改
        for k, v in self.SET_ON_ENTER.items():
            if k in self.bak:
                try:
                    setattr(a, k, v)
                except Exception:
                    pass
        return self

    def __exit__(self, *exc):
        a = self.app
        # 无条件还原，哪怕业务代码抛了异常
        for k, v in self.bak.items():
            try:
                setattr(a, k, v)
            except Exception:
                pass
        return False


def check(app):
    """收尾体检，返回 dict；全绿则 ok=True。
    只检查该 app 上真实存在的属性，PPT 也能直接调。"""
    d = {}
    for k in State.PROPS:
        if hasattr(app, k):
            try:
                d[k] = getattr(app, k)
            except Exception:
                pass
    d["ok"] = (d.get("DisplayAlerts", True) is True
               and d.get("ScreenUpdating", True) is True
               and d.get("Interactive", True) is True
               and d.get("Calculation", -4105) == -4105
               and d.get("CutCopyMode", 0) == 0)
    return d


def assert_clean(app):
    """体检不通过直接抛错。脚本结尾必须调它——不许带着脏状态报完成。"""
    d = check(app)
    if not d["ok"]:
        raise RuntimeError("WPS 状态未还原: %r" % d)
    return d


def unsaved_books(app):
    """列出所有 Saved=False 的工作簿，返回 [(序号, 名称, Saved), ...]。
    开工前先看一眼：别人的未保存改动不许被你的 Save 顺带存掉。"""
    out = []
    try:
        n = app.Workbooks.Count
    except Exception:
        return out
    for i in range(1, n + 1):
        try:
            wb = app.Workbooks.Item(i)
            out.append((i, nm(wb.Name), wb.Saved))
        except Exception:
            pass
    return out


def guard_saved(wb, allow_unsaved=False, on_unsaved="raise"):
    """动工作簿前先判 Saved。为 False 说明用户手上有未保存改动，
    直接 Save() 会把他的半成品一起存掉——必须先问用户。

    allow_unsaved=True 只在用户明确说"就是存我这个半成品"时用。
    on_unsaved='warn' 时只打印告警并继续（本次需要"照常写入、但不替用户保存"），
    由调用方自己决定要不要 Save。
    """
    if wb.Saved is False and not allow_unsaved:
        if on_unsaved == "warn":
            print("[wps_bulk] 目标工作簿有未保存修改（Saved=False）：照常写入，"
                  "但结束前不要替用户 Save")
            return wb
        raise RuntimeError("目标工作簿有未保存修改（Saved=False），先问用户，不许直接 Save")
    return wb


# ---------- 收尾展示（用户交付习惯：切表 + 选中） ----------

def show(app, wb, sh, addr=None, visible=True, unhide=False):
    """切表 + 选中目标区域（显性收尾）。
    勿扰模式只在过程勿扰，最后一步仍应切出来给用户看。

    坑 67：Select 前先查隐藏行列——选中一列 Hidden=True 的区域，用户什么也看不到。
    命中会打印告警；unhide=True 时顺手取消隐藏（列宽设回 8.43），
    **但这时绝不能 Save**，否则把用户的显示设置永久改了。
    """
    if visible:
        app.Visible = True
    wb.Activate()
    sh.Activate()
    warn = ""
    if addr:
        hid_cols, hid_rows = hidden_axes(sh, addr)
        if hid_cols or hid_rows:
            warn = ("目标区域含 %d 个隐藏列（%s）%s，用户看不到"
                    % (len(hid_cols), ",".join(hid_cols) or "-",
                       ("、%d 个隐藏行" % len(hid_rows)) if hid_rows else ""))
            print("[wps_bulk] " + warn + ("；已按 unhide=True 临时取消隐藏（不要保存）"
                                          if unhide else "；需要用户看到请传 unhide=True"))
            if unhide:
                try:
                    if hid_cols:
                        rng = sh.Range(addr)
                        rng.EntireColumn.Hidden = False
                        rng.EntireColumn.ColumnWidth = 8.43
                    if hid_rows:
                        sh.Range(addr).EntireRow.Hidden = False
                except Exception as e:
                    print("[wps_bulk] 取消隐藏失败：%s" % e)
        sh.Range(addr).Select()
    try:
        app.CutCopyMode = False
    except Exception:
        pass
    return nm(app.ActiveSheet.Name), (app.Selection.Address if addr else ""), warn


class Timer(object):
    """with W.Timer() as t: ... ; print(t.sec)
    用来给用户报"整块 vs 逐格"的真实耗时差。"""

    def __enter__(self):
        self.t = time.time()
        return self

    def __exit__(self, *exc):
        self.sec = time.time() - self.t
        return False
