# 文字（wps/kwps）的坑 · 坑 1~4、69~72

> wps-live-edit 坑库 · 文字分册。与表格/演示共用的铁律、双模式和收尾规则见根目录 SKILL.md。

## 坑 1：WPS 的 `Find.Execute(Replace=2)` 会**假成功**

它会返回 `True`，但文档一个字都没改，而且**不报错**。用 `cell.Range.Find`、`Content.Find` 都一样。这不是偶尔失败，是稳定复现的。

**不要用它做替换。** 改用字符定位法——先读出范围内文本，算出子串偏移，再直接对 `Range` 赋值：

```python
def replace_in_range(doc, rng, old, new):
    txt = rng.Text
    positions = []
    j = txt.find(old)
    while j >= 0:
        positions.append(rng.Start + j)
        j = txt.find(old, j + 1)
    for pos in sorted(positions, reverse=True):      # 从后往前，避免偏移错乱
        doc.Range(pos, pos + len(old)).Text = new
    return len(positions)
```

把文档的段落（**含表格单元格内的段落**）逐个过一遍就行。这样既绕开了 WPS 的 Find bug，又能精确保住段落格式。

## 坑 2：整段赋值会把格式污染到新文本

`rng.Text = 整段新文本` 时，新文本会继承该 Range 起始处的字符属性，实测会凭空长出**青色高亮底纹**（`HighlightColorIndex = 9999999`）和**红色字体**（`Font.Color = 255`）。

**做法：**
- 优先用「子串替换」（只替换命中的那几个字），不要整段重写。子串替换实测不会污染，新文本继承原位置的格式，正好。
- 万一还是脏了，事后统一清理：

```python
for i in range(1, doc.Tables(1).Range.Cells.Count + 1):
    c = doc.Tables(1).Range.Cells(i)
    c.Range.HighlightColorIndex = 0     # 清高亮
    c.Range.Font.Color = -16777216      # wdColorAutomatic，恢复"自动"色
```

注意 `-16777216` 是「自动色」，`0` 是「纯黑」，视觉一样但属性不同。原文档是自动色就还原成自动色，别改成本色。

## 坑 3：`os.replace()` 跨盘会失败

把临时文件搬到另一个盘（例如 C: → E:）会报 `[WinError 17] 系统无法将文件移到不同的磁盘驱动器`。跨盘一律用 `shutil.copy()`（要保留元数据用 `shutil.copy2`）。

## 坑 4：旧版 .doc（二进制格式）的字节校验

WPS 保存 `.doc` 后想确认改动真的落盘，用 UTF-16LE 直接搜关键词：

```python
data = open(path, "rb").read()
print(旧文本.encode("utf-16-le") in data, 新文本.encode("utf-16-le") in data)
```

比重新用 COM 读一遍更硬。


## 坑 69：`doc.Content.Delete()` 整篇重写会覆盖用户手改

**现象**：为了修 4 处排版（表格跨页、副标题元信息换行、列宽过窄导致角色名折行、章标题在页底只带一行正文），连续 5 次执行「清空正文 → 整篇重写」，用户看着同一份文档被反复重写；期间他手工改过的编制人、更新频率被其中一次覆盖，事后要补。

**根因**：把"整篇新建"的写法用在"排版微调"上。`Content.Delete()` + 重写全部 block 是最省事、也最伤用户改动的路径——它把"哪些是用户改的"这个信息彻底丢掉，而且重写次数越多，覆盖的概率越高。

**正确写法**：先判定，再动手。

```python
stat = W.doc_stat(doc)          # 写入前先取指纹
if 首次创建:
    pass                        # 允许整篇写
else:
    # 默认局部改：字符定位 / 段落格式 / 单元格 Range / 页眉页脚
    ...
    if 必须整篇重写:
        bak = W.backup_copy(doc, tag="rewrite")   # SaveCopyAs，不动当前文档路径
        print("已备份:", bak)                      # 并且必须在回复里告知用户会覆盖手改
```

`W.doc_stat()` 返回 `{name, saved, chars, paragraphs, tables, shapes}`：`saved is False` 说明用户有未保存改动（先问）；`paragraphs` / `tables` 与脚本预期不符说明用户手改过（改走局部改或先确认）。

**如何验证**：脚本开头打印 `doc_stat`；改完再取一次，段落数变化应等于预期增量，而不是"变成我写的那一版"。

## 坑 70：文字组件的 `DisplayAlerts` 是 -1/-2/0，不是 True/False

**现象**：`W.check(app)` 在文字组件上返回 `ok=False`，`DisplayAlerts` 显示 `-2`。很容易被当成"自己把开关改坏了"，于是再写一个修复脚本去拨回 `True`——拨不动，`-2` 本来就是合法值。

**根因**：文字（Word/kwps）的 `DisplayAlerts` 是 `WdAlertLevel`：`-1` wdAlertsAll、`-2` wdAlertsMessageBox（本机默认）、`0` wdAlertsNone；表格才是 True/False。v19 及之前 `check()` 用 `is True` 判定，`-2` 直接被判脏。

**顺带发现**：演示（PPT）的 `DisplayAlerts` 是 `1`=ppAlertsNone、`2`=ppAlertsAll，同样不是 True/False——v19 的 `check()` 在 PPT 上也一直误报（2026-11-26 真机复现：wpp `DisplayAlerts=2` → `ok=False`）。这次一并修了。

**正确写法**：v20 起 `check()` 按组件分支。组件判断走 `W.component(app)`，按对象模型里真实存在的集合识别（`Documents` / `Workbooks` / `Presentations`），**不看 `app.Name`**（表格的 app.Name 会伪装成 `Microsoft Excel`，坑 65）。

```python
d = W.check(app)        # 多了一个 component 字段
# 文字：DisplayAlerts=-1/-2 → ok=True，只有 0 判脏
# 演示：2 → ok=True，只有 1 判脏
# 表格：True → ok=True，False 判脏（原逻辑不变）
```

**如何验证**：真机三种组件各跑一次 `print(W.check(app))`，`component` 与 `ok` 都对得上。2026-11-26 实测：et → `excel/True`，wpp → `ppt/True`。

## 坑 71：文字表格排版三件套（跨页 / 表后首段 / 列宽）

三条都在一份 4 章 20 节的方案类文档上稳定复现：

1. **表格跨页**：表头留在页底、表体翻到下一页。→ 除最后一行外全部 `KeepWithNext=True`（`W.keep_table(tbl)`，只做 2 次 Range 级调用，不逐行循环）。
2. **表后首段贴表**：`SpaceBefore` 为 0；只设 `CharacterUnitFirstLineIndent`（按字符缩进）在表格后可能不生效。→ `SpaceBefore >= 6` + **绝对** `FirstLineIndent = 24`（12pt 字 = 2 字符）兜底（`W.space_after_table(par)`）。
3. **列宽过窄折行**："某某业务管理员" 8 个字在 18% 列宽里必折行。→ `PreferredWidthType = 2` + `PreferredWidth` 百分比，含长角色名的列**不低于 22%**（`W.table_widths(tbl, pcts)`，pcts 长度须等于列数、合计 100，写错直接抛错）。

```python
tbl = doc.Tables.Item(1)
W.keep_table(tbl)
W.table_widths(tbl, [22, 46, 32])
W.space_after_table(doc.Paragraphs.Item(表后首段序号))
```

**注意**：不要为了改列宽整表重建——`Cell.Range.Text` 替换能保住列宽和用户手改内容，重建会把两者一起丢掉。

**如何验证**：导 PDF 渲染 PNG 看（坑 72），跨页与折行肉眼可见，不用读属性。

## 坑 72：排版自检要"导 PDF → 渲染 PNG → 攒一批改一次"

**现象**：改一处排版 → 整篇重写 → 再看 → 又发现一处 → 再重写。5 轮下来文档被重写 5 次，坑 69 的现场就是这么来的。

**根因**：COM 读文本判断不出排版问题。跨页、折行、孤行、列宽、副标题换行都是渲染层的事，读 `Range.Text` 永远读不出来。

**正确写法**：

```python
pngs = W.export_pdf_png(doc, dpi=110)   # 返回 PNG 路径列表，默认落临时目录
print(pngs)                             # 逐页看，把问题列成一批
# 一次性改完，再导一次同样几页对照
```

`doc.ExportAsFixedFormat(path, 17)`（17 = `wdExportFormatPDF`）+ PyMuPDF 渲染；新版包名 `pymupdf`、老版 `fitz`，helper 两个都试。不依赖界面、勿扰模式可用、未保存的文档也能导。

**如何验证**：PNG 张数 = PDF 页数；改完后问题清单里每一条都能在 PNG 上看到已修好，而不是"回读属性说改好了"。
