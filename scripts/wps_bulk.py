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
  坑 68  State 默认把 Calculation 拨回自动，大批量写入要用 manual_calc=True
  坑 69  文档已有内容时禁止 Content.Delete() 整篇重写，会覆盖用户手改
  坑 70  文字组件的 DisplayAlerts 是 -1/-2/0，按表格的 True/False 判会误报脏状态
  坑 71  表格排版三件套：整表防跨页 / 表后首段间距 / 列宽按百分比
  坑 72  排版自检先导 PDF 渲染 PNG 逐页看，问题攒一批改一次，别改一处重写一次
  坑 73  用户说「我选中的位置」先读 selection()，WPS 的 Selection 没有 .Type
  坑 74  PasteSpecial 整块贴格式后多出的行要 ClearFormats + 对齐下一行行高
  坑 75  WPS 只把第一个表格实例注册进 COM，第二个挂不上；et.Application 在正式版已失效
  坑 76  Range.Value 赋值会吃掉真实文本前缀 `'`（19 字符变 18），只能 Copy/PasteSpecial
  坑 77  General 下写 18 位纯数字字符串转科学计数法不可逆，先 '@' 写完再改回
  坑 78  Copy 后不 Activate 目标表会贴残留剪贴板，且零报错
  坑 79  show(unhide=True) 只取消隐藏、不动列宽；ColumnWidth 与 XML width 恒差 0.625
  坑 80  删主表行后，其他 sheet 引用主表的公式会集体失真，必须从母版固化值
  坑 81  删行/筛选后 End(xlUp) 会漏读，核行数统一用 CountA / CountIf
  坑 82  win32com 返回值已是 Python str，写 .Split() / .Trim() 会 AttributeError
  坑 83  State 收尾还原「WPS 默认状态」而不是用户原值；否则 check() 会误报
  强制规则 A  app 级 5 开关必须备份-修改-还原

用法：
    import sys; sys.path.insert(0, r"<技能目录>\\scripts")
    import wps_bulk as W

    app = W.attach()                      # 挂载已开 WPS 表格，绝不 Dispatch / Quit（多 ProgID 尝试链）
    print(W.selection(app))               # 用户说「选中的位置」时先读这个并回显
    with W.State(app, manual_calc=True):  # 备份-改-还原 5 开关；大批量写入切手动计算（保存前 CalculateFull）
        wb = W.book(app, "台账")           # 按名关键字找工作簿
        sh = W.sheet(wb, "明细")           # 按名关键字找 sheet
        v  = W.read(sh, "A1:J100")         # 整块读，一次 COM 往返
        W.write(sh, "A2:J101", rows)        # 整块写，一次 COM 往返（失败自动降级并告警）
        W.write_text(sh, "K2:K101", vals)  # 仅在必须逐值写入时用；整块搬运优先 copy_paste_values（坑 84）
        W.copy_paste_values(sh, "A2:CO99", sh2, "A2")   # 整块搬运（保前缀保精度）
        addr, n0, n1 = W.bounded(sh)       # UsedRange 有界化
        print(W.scan(sh, addr))            # 扫字面 # + 真实错误码（-2146826246 → #N/A）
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


TABLE_PROGIDS = ("ket.Application", "Excel.Application", "KET.Application", "et.Application")


def attach(progid=None, heal=True):
    """挂载用户已开的 WPS 表格，绝不 Dispatch / Quit。

    progid=None 时按 TABLE_PROGIDS 顺序逐个试，第一个挂上的胜出（坑 75）。
    **不要按「正式版 / 抢先版」区分 ProgID**：2026-11-27 实测正式版 12.1.0.29670 上
    `et.Application` 直接报「无效的类字符串」，只有 `ket.Application` 能通。
    传具体 progid 则只试那一个（兼容旧调用）。

    heal=True：属性读不出来时自动重建 win32com 类型库缓存再挂一次（坑 65）。
    2026-11-13 现场：attach 成功、Windows.Count 正常，但 wb.Name 全部
    AttributeError('Item.Name')——是 gen_py 缓存坏了，不是 WPS 卡死。
    """
    cands = (progid,) if progid else TABLE_PROGIDS
    app = None
    used = None
    last = None
    for pid in cands:
        try:
            app = win32.GetActiveObject(pid)
            used = pid
            break
        except Exception as e:
            last = "%s → %s" % (pid, e)
    if app is None:
        raise RuntimeError(
            "所有 ProgID 都挂不上（WPS 表格是否真的开着？）。最后一次错误：%s" % last)
    progid = used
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
    except Exception:
        n_after = n_before
    if n_before is not None and n_after != n_before:
        # EnsureDispatch 在挂不上时会 CoCreateInstance 新起一个实例；继续用它
        # 等于违反铁律「挂载不新建」，还可能静默改到另一实例上的同名工作簿。
        raise RuntimeError(
            "重建类型缓存后工作簿数由 %d 变成 %d，可能挂到了另一个 WPS 实例"
            "（铁律：挂载不新建）。请重启 WPS 后重试，或人工确认目标实例。" % (n_before, n_after))
    return app2


def nm(s):
    """名称归一化：去不换行空格、全角空格、首尾空白"""
    return (s or "").replace("\xa0", " ").replace("\u3000", " ").strip()


def component(app):
    """判断挂到的是哪一类组件：'word' / 'excel' / 'ppt' / ''。

    **不看 app.Name** —— WPS 表格的 app.Name 会伪装成 "Microsoft Excel"（坑 65）。
    按对象模型里真实存在的集合判断：Documents / Workbooks / Presentations。
    """
    for attr, name in (("Documents", "word"),
                       ("Workbooks", "excel"),
                       ("Presentations", "ppt")):
        try:
            getattr(app, attr)
            return name
        except Exception:
            continue
    return ""


def selection(app):
    """读用户当前选中的区域（坑 73），返回 dict：

    {workbook, sheet, address, row, col, rows, cols, count, text}

    用户说「我选中的位置 / 这里 / 这块」时，**第一步就是读它并回显**，别猜。
    WPS 表格的 `app.Selection` 直接就是 Range，**没有 `Selection.Type`**
    （那是 Excel 才有的属性，读会抛异常，别写 `if app.Selection.Type == 2`）。
    无选区时返回活动单元格。多选区时 address 形如 `$A$1:$C$3,$E$5`。
    """
    wb = app.ActiveWorkbook
    sh = app.ActiveSheet
    rng = app.Selection
    d = {"workbook": nm(wb.Name), "sheet": nm(sh.Name),
         "address": rng.Address, "row": rng.Row, "col": rng.Column,
         "count": rng.Count, "rows": None, "cols": None, "text": ""}
    try:
        d["rows"], d["cols"] = rng.Rows.Count, rng.Columns.Count
    except Exception:
        pass
    try:
        d["text"] = (rng.Text or "").strip()
    except Exception:
        pass
    return d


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
    """**已废弃**：未做 Activate，大区域会静默贴残留剪贴板（坑 78）。
    保留只为兼容旧脚本，内部已转调 copy_paste_values。新脚本请直接用后者。"""
    dst_sh = dst_sh or src_sh
    print("[wps_bulk] copy_values 已废弃（未做 Activate，坑 78），已转调 copy_paste_values")
    return copy_paste_values(src_sh, src_addr, dst_sh, dst_addr)


def copy_paste_values(src_sh, src_addr, dst_sh, dst_addr, paste_type=-4163, verify=True):
    """整块值搬运：严格 Activate 顺序，保文本前缀、保整数精度（坑 76 / 78）。

    为什么不用 W.write：源数据里 `'1234567890123456789` 这种 **`'` 是真字符**（19 字符，示例串、非真实号码），
    `Value` / `Value2` / `Formula` 四种写法都会被 WPS 当文本前缀吃掉只剩 18 字符；
    18 位纯数字在 General 下还会被转成科学计数法，精度不可逆丢失。
    只有 Copy + PasteSpecial(-4163) 能逐字保留（2026-11-27 实测 93 列 0 差异）。

    顺序必须是：源簿 Activate → 源表 Activate → Select → Copy
              → 目标簿 Activate → 目标表 Activate → Select → PasteSpecial
    少任何一步，WPS 会在非活动表上把剪贴板里的旧内容贴进去，且**零报错**
    （427 万格实测：行序整体错位、差异数纹丝不动）。

    paste_type：-4163 = xlPasteValues（默认）；-4122 = xlPasteFormats；-4104 = 全部。
    返回 (行数, 列数)。verify=True 时校验 CutCopyMode 已归零；只有贴值/全部
    （-4163 / -4104）才额外校验目标首格非空，只贴格式时目标本来就没有值。
    """
    app = src_sh.Application
    src_wb, dst_wb = src_sh.Parent, dst_sh.Parent
    src_rng = src_sh.Range(src_addr)
    dst_rng = dst_sh.Range(dst_addr)
    n_rows, n_cols = src_rng.Rows.Count, src_rng.Columns.Count

    src_wb.Activate()
    src_sh.Activate()
    src_rng.Select()
    src_rng.Copy()

    dst_wb.Activate()
    dst_sh.Activate()
    dst_rng.Select()
    dst_rng.PasteSpecial(paste_type)

    try:
        app.CutCopyMode = False
    except Exception:
        pass

    # 只有“贴值/全部”才校验首格非空；-4122 只贴格式，目标单元格本来就没有值
    if verify and paste_type in (-4163, -4104):
        try:
            first = dst_rng.Cells(1, 1).Value
        except Exception:
            first = None
        if first is None or (isinstance(first, str) and not first.strip()):
            raise RuntimeError(
                "粘贴后目标首格 %s 为空 —— 多半是剪贴板残留或没贴到目标表（坑 78）"
                % dst_addr)
        try:
            if app.CutCopyMode:
                print("[wps_bulk] 粘贴后 CutCopyMode 仍为 %r，剪贴板未清干净"
                      % (app.CutCopyMode,))
        except Exception:
            pass
    return n_rows, n_cols


def write_text(sh, addr, rows):
    """文本安全写入（坑 77）：先 `NumberFormat='@'` → 写值 → 再还原原格式。

    **适用范围（v25 收窄，坑 84）**：只在「无法整块搬运、必须逐值写入」时用。
    源表已有正确值时一律 `copy_paste_values`（走剪贴板，不经值解析）：这类列不设
    `NumberFormat`、不转文本、不重写，`'` 前缀也不该走 write 路径。

    General 下直接写 18 位纯数字字符串会被当数字，变成 3.02E+17 科学计数法，
    精度不可逆丢失（2026-11-27 实测 45897 行全丢）。
    反过来「先 General 再写」必转数字；「先 @ 写入再改 General」值仍是文本，安全。
    """
    rng = sh.Range(addr)
    try:
        bak = rng.NumberFormat
    except Exception:
        bak = None
    rng.NumberFormat = "@"
    mode = write(sh, addr, rows)
    try:
        rng.NumberFormat = bak if bak else "General"
    except Exception:
        rng.NumberFormat = "General"
    return mode


def trim_extra_rows(sh, first_extra_row, n_extra, col_from="A", col_to="P", ref_row=None):
    """格式尾插后裁掉多余行（坑 74）：清格式 + 对齐行高，返回处理行数。

    场景：从上一块整块复制 5 行格式（块头 + 4 条数据），本期只有 2 条差异，
    多出的 2 行会留下「A 列加粗 + 全边框」的空框。
    要点：`ClearFormats()` **清不掉行高**，必须单独设；行高参照取多余区**下一行**的
    `RowHeight`，不要硬写 13.5（不同表默认行高不同）。
    """
    if n_extra <= 0:
        return 0
    last = first_extra_row + n_extra - 1
    sh.Range("%s%d:%s%d" % (col_from, first_extra_row, col_to, last)).ClearFormats()
    ref = ref_row if ref_row else (last + 1)
    try:
        sh.Rows("%d:%d" % (first_extra_row, last)).RowHeight = sh.Rows(ref).RowHeight
    except Exception as e:
        print("[wps_bulk] 多余行 %d~%d 行高对齐失败（%s），请目视确认"
              % (first_extra_row, last, e))
    return n_extra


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
    bad = 0
    try:
        fcs = sh.Range(addr).FormatConditions
        cnt = fcs.Count
    except Exception as e:
        print("[wps_bulk] 读不到条件格式集合（%s）：无法确认该区域有没有数据条" % e)
        return 0
    for i in range(1, cnt + 1):
        try:
            try:
                fc = fcs.Item(i)             # 多数环境可用
            except Exception:
                fc = fcs(i)                  # Excel 集合也常写作 fcs(i)
            if fc.Type == 4:                 # xlDataBar
                fc.BarFillType = 0           # WPS：0 = 实心
                if axis_none:
                    fc.AxisPosition = 2      # xlDataBarAxisNone
                n += 1
        except Exception:
            bad += 1
            continue
    # 坑 64 的全部意义就是「回读值不等于效果」，这里不许再制造静默失败
    if cnt > 0 and n == 0:
        print("[wps_bulk] 该区域有 %d 个条件格式，但没有一个被识别为数据条（Type==4）"
              "——请导出 PNG 或人工确认，不要当作「无数据条」" % cnt)
    elif bad:
        print("[wps_bulk] 有 %d 个条件格式处理失败（共 %d 个），请导 PNG 确认效果" % (bad, cnt))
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


# Excel / WPS 的错误值在 .Value 里是整数错误码，不是 "#N/A" 字符串（坑 37）
ERROR_CODES = {
    -2146826281: "#DIV/0!",
    -2146826246: "#N/A",
    -2146826259: "#NAME?",
    -2146826288: "#NULL!",
    -2146826252: "#NUM!",
    -2146826265: "#REF!",
    -2146826273: "#VALUE!",
}


def scan(sh, addr=None, max_report=12, max_rows=3000):
    """整块扫异常值：字面 # 文本 + 真实错误码。一次 COM 往返。
    addr 为 None 时用 UsedRange，但自动截断到 max_rows 行。
    返回 (计数 dict, 前若干命中 [(行, 列, 值)], 截断说明)。

    实现说明（2026-12 实测修正，坑 37）：
      * 真实错误值（=NA()、=1/0 等）在 `.Value` 里是负数错误码（如 -2146826246），
        必须按 ERROR_CODES 映射成 "#N/A"；这类值在 `.Text` 里才是 "#..."。
      * WPS 的**多格 Range.Text 返回 None**（2026-12 实测，单格才返回字符串），
        所以不能靠整块 `.Text` 扫错误；隐藏列也不影响 `.Value` 读取。
      * 列宽不足产生的显示 `####` 不会出现在 `.Value` 里，本函数只能识别
        **单元格内容真的是 `####` 文本**的情况；要看列宽溢出请 `show()` 后导 PNG 目视。
    """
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
            key = None
            if isinstance(x, str) and x.startswith("#"):
                key = "####(列宽)" if set(x) == {"#"} else x
            elif isinstance(x, int) and not isinstance(x, bool) and x in ERROR_CODES:
                key = ERROR_CODES[x]
            if key:
                c[key] += 1
                if len(hits) < max_report:
                    hits.append((i + 1, j + 1, key))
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
            if isinstance(va, (int, float)) and not isinstance(va, bool) \
                    and isinstance(vb, (int, float)) and not isinstance(vb, bool):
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

def _norm_prop(k, v):
    """把开关值归一成「开 / 关」语义，只用于判断「状态是否同一」（坑 83）。

    DisplayAlerts 在文字组件是 -1/-2/0、演示是 1/2、表格是 True/False ——
    数值不同但语义相同的，不该算「被改过」。
    """
    if k == "DisplayAlerts":
        return v not in (0, False, None)
    if k == "CutCopyMode":
        return bool(v)
    return v


def default_alerts(app):
    """返回该组件「警告开着」的默认值（坑 83）。

    表格 True / 文字 -2（wdAlertsMessageBox，本机默认就是 -2）/ 演示 2（ppAlertsAll）。
    真正要保证的只是「不是关掉」，取值与该组件原生默认对齐即可。
    """
    try:
        comp = component(app)
    except Exception:
        comp = "excel"
    if comp == "word":
        return -2
    if comp == "ppt":
        return 2
    return True


class State(object):
    """with W.State(app): 自动备份-修改-finally 还原 5 个开关。

    **所有脚本一律用它，禁止手写 `bak = app.DisplayAlerts` 一类备份还原。**
    手写版只要中途抛异常，还原那行就永远执行不到——2026-11-10 事故就是这么来的
    （`DisplayAlerts` 永久留 False，用户关表格不再提示保存）。

    PPT 兼容：PPT 的 app 上只有 DisplayAlerts，其余属性不存在，
    这里全部走 hasattr / try 容错，不会因为照抄表格代码一路抛异常（坑 46）。

    **收尾还原的是「WPS 默认状态」，不是「用户开工时的值」**（坑 83）：用户几乎不会
    主动把计算模式设成手动、或关掉警告；按原值还原反而会让 check() 把「忠实还原」
    误判成脏，甚至诱导执行者手写 app.Calculation = -4105 —— 那才是真改用户设置。
    开工时确实不是默认值的，收尾会打印一行差异告警，写进给用户的汇报里即可。
    """

    PROPS = ("DisplayAlerts", "ScreenUpdating", "Interactive", "Calculation", "CutCopyMode")
    SET_ON_ENTER = dict(DisplayAlerts=False, ScreenUpdating=True, Interactive=True,
                        Calculation=-4105, CutCopyMode=False)
    # 收尾要还原到的「默认状态」（坑 83）。DisplayAlerts 按组件取，见 default_alerts。
    RESTORE = dict(ScreenUpdating=True, Interactive=True,
                   Calculation=-4105, CutCopyMode=False)

    def __init__(self, app, manual_calc=False, screen_off=False):
        """
        manual_calc=True  进入时切手动计算（xlCalculationManual=-4135），适合大批量写入
                          （坑 17 / 坑 68）；**退出按 WPS 默认状态还原为自动**（坑 83）。
                          **手动计算期间保存前必须自己 app.CalculateFull()**（坑 60）。
        screen_off=True   进入时关屏幕刷新（ScreenUpdating=False），纯后台批量再省一次重绘。
        默认参数行为与 v18 之前完全一致，既有脚本不受影响。
        """
        self.app = app
        self.bak = {}
        self.override = {}
        if manual_calc:
            self.override["Calculation"] = -4135        # xlCalculationManual
        if screen_off:
            self.override["ScreenUpdating"] = False

    def __enter__(self):
        a = self.app
        # 先备份全部存在且读得出来的开关（备份必须在修改之前）
        for k in self.PROPS:
            if hasattr(a, k):
                try:
                    self.bak[k] = getattr(a, k)
                except Exception:
                    pass
        # 再修改（override 覆盖默认值）
        target = dict(self.SET_ON_ENTER)
        target.update(self.override)
        for k, v in target.items():
            if k in self.bak:
                try:
                    setattr(a, k, v)
                except Exception:
                    pass
        return self

    def __exit__(self, *exc):
        a = self.app
        # 无条件按「WPS 默认状态」还原，哪怕业务代码抛了异常（坑 83）。
        # 不还原 self.bak：bak 只用来判断"要不要告警"，不参与还原。
        restored = dict(self.RESTORE)
        restored["DisplayAlerts"] = default_alerts(a)
        diffs = []
        for k, v in restored.items():
            if k not in self.bak:          # 开工时不存在 / 读不出的属性不碰（PPT、文字）
                continue
            try:
                setattr(a, k, v)
            except Exception:
                continue
            if _norm_prop(k, self.bak.get(k)) != _norm_prop(k, v):
                diffs.append("%s %r→%r" % (k, self.bak.get(k), v))
        if diffs:
            print("[wps_bulk] 开工时这些开关不是 WPS 默认值，收尾已按默认恢复：%s"
                  "（坑 83；要保留原设置请自己改回）" % "；".join(diffs))
        return False


def check(app):
    """收尾体检，返回 dict；全绿则 ok=True。
    只检查该 app 上真实存在的属性，PPT / 文字也能直接调。

    **判据是「WPS 默认状态」，不是「用户开工时的值」**（坑 83）：State 收尾就是按默认
    状态还原的，所以正常路径不会误报；开工时本来就不是默认值的，State 会打印差异告警。

    按组件分别判定 DisplayAlerts（坑 70）：
      - 文字（Word/kwps）：合法值 -1(wdAlertsAll) / -2(wdAlertsMessageBox) / 0(wdAlertsNone)，
        只有 0 算脏；本机默认就是 -2，按 True/False 判会把正常状态报成「开关没还原」。
      - 演示（PPT）：1(ppAlertsNone) / 2(ppAlertsAll)，只有 1 算脏。
      - 表格（Excel/et）：True/False（或 -1），False 算脏。
    """
    d = {}
    for k in State.PROPS:
        if hasattr(app, k):
            try:
                d[k] = getattr(app, k)
            except Exception:
                pass
    comp = component(app)
    d["component"] = comp
    if comp == "word":
        ok_alert = d.get("DisplayAlerts", -1) not in (0,)
    elif comp == "ppt":
        ok_alert = d.get("DisplayAlerts", 2) not in (0, 1)
    else:
        ok_alert = d.get("DisplayAlerts", True) in (True, 1, -1)
    d["ok"] = (ok_alert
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


def guard_saved(obj, allow_unsaved=False, on_unsaved="raise"):
    """动文档前先判 Saved。为 False 说明用户手上有未保存改动，
    直接 Save() 会把他的半成品一起存掉——必须先问用户。

    obj 可以是工作簿（wb）也可以是文字文档（doc），两者都有 Saved。
    allow_unsaved=True 只在用户明确说"就是存我这个半成品"时用。
    on_unsaved='warn' 时只打印告警并继续（本次需要"照常写入、但不替用户保存"），
    由调用方自己决定要不要 Save。
    """
    # 表格 / 文字的 Saved 是 True/False，演示（PPT）返回 0/1 —— `is False` 会漏判 0
    try:
        saved = obj.Saved
    except Exception:
        saved = None
    if saved in (False, 0) and not allow_unsaved:
        if on_unsaved == "warn":
            print("[wps_bulk] 目标文档有未保存修改（Saved=False）：照常写入，"
                  "但结束前不要替用户 Save")
            return obj
        raise RuntimeError("目标文档有未保存修改（Saved=False），先问用户，不许直接 Save")
    return obj


# ---------- 文字文档：重写 vs 局部改（坑 69 / 70 / 71 / 72） ----------

def doc_stat(doc):
    """文字文档指纹：{name, saved, chars, paragraphs, tables, shapes}。

    写入前先取一次，和脚本预期比对（坑 69）：
      - `saved is False` → 用户有未保存改动，先问；
      - `paragraphs` / `tables` 与脚本预期对不上 → 说明用户手改过，改走局部改或先确认，
        不要直接 `doc.Content.Delete()` 整篇重写。
    """
    d = {"name": None, "saved": None, "chars": None,
         "paragraphs": None, "tables": None, "shapes": None}
    try:
        d["name"] = nm(doc.Name)
    except Exception:
        pass
    try:
        d["saved"] = doc.Saved
    except Exception:
        pass
    for k, fn in (("chars", lambda: doc.Characters.Count),
                  ("paragraphs", lambda: doc.Paragraphs.Count),
                  ("tables", lambda: doc.Tables.Count),
                  ("shapes", lambda: doc.Shapes.Count)):
        try:
            d[k] = fn()
        except Exception:
            pass
    return d


def backup_copy(doc, tag=None):
    """整篇重写前的保险：把当前文档另存一份副本，返回副本路径（坑 69）。

    优先 `SaveCopyAs` —— 只写副本，**不改变当前文档的路径**。文件名 =
    原名_bak_YYYYmmdd_HHMMSS[_tag].docx，与原件同目录。

    **WPS 12.0 实测 `SaveCopyAs` 直接抛「发生意外」**（2026-12，连纯 ASCII 路径也失败），
    所以带磁盘复制兜底：文档已保存到磁盘且 `Saved` 为 True/1 时 `shutil.copy2`，
    效果等价；有未保存改动或 Saved 读不出时拒绝静默复制旧文件，直接报错让调用方先保存。
    """
    import os
    import shutil
    full = doc.FullName
    stem, ext = os.path.splitext(full)
    ts = time.strftime("%Y%m%d_%H%M%S")
    dst = "%s_bak_%s%s%s" % (stem, ts, ("_" + tag) if tag else "", ext or ".docx")
    try:
        doc.SaveCopyAs(dst)
        return dst
    except Exception as e:
        print("[wps_bulk] SaveCopyAs 失败（%s），改用磁盘副本兜底" % e)
    try:
        saved = doc.Saved
    except Exception:
        saved = None
    if full and os.path.isfile(full) and saved in (True, 1):
        shutil.copy2(full, dst)
        return dst
    raise RuntimeError(
        "SaveCopyAs 失败，且文档有未保存改动（Saved=False），无法生成可靠副本；"
        "请先保存文档再重试（坑 69）")


def export_pdf_png(doc, pdf_path=None, png_dir=None, dpi=110, pages=None):
    """导 PDF 再逐页渲染 PNG —— 排版自检用（坑 72）。返回 PNG 路径列表。

    `doc.ExportAsFixedFormat(path, 17)`（17 = wdExportFormatPDF）+ PyMuPDF 渲染，
    不依赖 WPS 界面，勿扰模式下也能看。
    默认写到临时目录（PDF 与 PNG 同名前缀），`pages` 只渲染指定页（1 起）。
    """
    import os
    import tempfile
    full = ""
    try:
        full = doc.FullName or ""
    except Exception:
        pass
    stem = os.path.splitext(os.path.basename(full))[0] or "doc"
    if pdf_path is None:
        pdf_path = os.path.join(tempfile.gettempdir(),
                                "%s_%s.pdf" % (stem, time.strftime("%Y%m%d_%H%M%S")))
    if png_dir is None:
        png_dir = os.path.splitext(pdf_path)[0] + "_png"
    if not os.path.isdir(png_dir):
        os.makedirs(png_dir)
    doc.ExportAsFixedFormat(pdf_path, 17)          # 17 = wdExportFormatPDF
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf                # 老版本 PyMuPDF 的包名
        except ImportError:
            raise RuntimeError('排版自检需要 PyMuPDF（AGPL-3.0，见 SKILL.md「依赖与许可」）：'
                               'pip install "pymupdf>=1.23,<2"')
    d = pymupdf.open(pdf_path)
    out = []
    try:
        for i, page in enumerate(d):
            if pages and (i + 1) not in pages:
                continue
            p = os.path.join(png_dir, "p%02d.png" % (i + 1))
            page.get_pixmap(dpi=dpi).save(p)
            out.append(p)
    finally:
        d.close()
    return out


def keep_table(tbl, keep_last=False):
    """整表防跨页：全表 `KeepWithNext=True`，再把最后一行关掉（坑 71）。

    只做 2 次 Range 级调用，不逐行循环。不设的话表头会留在页底、表体翻到下一页。
    `keep_last=True` 表示连最后一行也要跟下一段同页（表格后面紧跟小标题时用）。
    """
    tbl.Range.ParagraphFormat.KeepWithNext = True
    if not keep_last:
        try:
            tbl.Rows.Item(tbl.Rows.Count).Range.ParagraphFormat.KeepWithNext = False
        except Exception:
            pass
    return tbl.Rows.Count


def table_widths(tbl, pcts):
    """按百分比给列宽（坑 71）：`PreferredWidthType=2` + `PreferredWidth=百分比`。

    `pcts` 长度必须等于列数、合计 100，否则直接抛错（写错列宽比不写更难查）。
    含"某某某业务管理员"这类 8 字角色名的列**不低于 22%**，否则一定折行。
    """
    n = tbl.Columns.Count
    if len(pcts) != n:
        raise ValueError("列宽百分比个数 %d 与表格列数 %d 不一致" % (len(pcts), n))
    if abs(sum(pcts) - 100) > 0.01:
        raise ValueError("列宽百分比合计应为 100，实际 %r" % (sum(pcts),))
    for i, w in enumerate(pcts, 1):
        c = tbl.Columns.Item(i)
        c.PreferredWidthType = 2        # wdPreferredWidthPercent
        c.PreferredWidth = w
    return n


def space_after_table(par, before=6, first_indent=24):
    """表格紧跟的正文段落：段前 >=6pt + 绝对首行缩进兜底（坑 71）。

    `CharacterUnitFirstLineIndent`（按字符）在表格后可能不生效，所以先设字符数、
    再设绝对磅值（12pt 字 = 2 字符 ≈ 24）——绝对磅值后设，不会被字符数覆盖掉。
    """
    pf = par.Format
    pf.SpaceBefore = before
    try:
        pf.CharacterUnitFirstLineIndent = 2
    except Exception:
        pass
    # WPS 实测：字符单位一旦设过（charUnit=2），再写 FirstLineIndent 不生效，
    # 读回来仍是 21pt（10.5pt 字 × 2 字符）。必须先把字符单位清零，绝对磅值才落得下。
    try:
        pf.CharacterUnitFirstLineIndent = 0
    except Exception:
        pass
    pf.FirstLineIndent = first_indent
    return pf


# ---------- 收尾展示（用户交付习惯：切表 + 选中） ----------

def set_col_width(sh, col, xml_width, hidden=False):
    """按 XML `<col width>` 语义设列宽（坑 79 附带发现）。

    COM 的 `ColumnWidth` 与保存后 XML 的 `width` **恒定差 0.625**（WPS 字符宽含 padding）：
    想得到 XML width=10.875，COM 要设 10.25。这个函数替你扣掉。
    """
    c = sh.Columns(col)
    c.Hidden = False
    c.ColumnWidth = round(xml_width - 0.625, 4)
    c.Hidden = hidden
    return c.ColumnWidth


def fix_zero_col_width(rng, default=8.43, max_cols=256):
    """取消隐藏后，只给「宽度真为 0」的列补默认宽（坑 79）。

    ⛔ 不要写 `rng.EntireColumn.ColumnWidth = 8.43`：那是**无差别覆盖**，
    模板精心设的列宽全塌（窄列还会把 11 位手机号显示成 1.88E+10）。
    隐藏列本来就没丢宽度，取消隐藏自然恢复原宽，根本不需要重设。
    """
    try:
        cols = min(rng.Columns.Count, max_cols)
    except Exception:
        return 0
    fixed = 0
    for i in range(1, cols + 1):
        try:
            c = rng.EntireColumn(i)
            if c.ColumnWidth == 0:
                c.ColumnWidth = default
                fixed += 1
        except Exception:
            continue
    return fixed


def show(app, wb, sh, addr=None, visible=True, unhide=False):
    """切表 + 选中目标区域（显性收尾）。
    勿扰模式只在过程勿扰，最后一步仍应切出来给用户看。

    坑 67：Select 前先查隐藏行列——选中一列 Hidden=True 的区域，用户什么也看不到。
    命中会打印告警；unhide=True 时**只取消隐藏、不动列宽**（坑 79，
    改宽度会把模板列宽全塌），**这时绝不能 Save**，否则把用户的显示设置永久改了。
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
                        _rng = sh.Range(addr)
                        _rng.EntireColumn.Hidden = False
                        n_fix = fix_zero_col_width(_rng)
                        if n_fix:
                            print("[wps_bulk] %d 列宽度为 0，已补默认宽（其余列宽未动）" % n_fix)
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
