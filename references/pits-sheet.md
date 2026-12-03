# 表格（et/ket）的坑 · 坑 5~68、73~84

> wps-live-edit 坑库 · 表格分册（坑号按历史编号保留，与各处交叉引用一致）。与文字/演示共用的铁律、双模式和收尾规则见根目录 SKILL.md。

## 坑 5：逐格写入会超时

`sh.Cells(r, c).Value = v` 逐格写几十行 × 几列（数百次 COM 调用）就会明显变慢，量一大直接超时。COM 每次跨进程调用都有固定开销，单元格级别调用累积后非常慢。

**必须用 `Range.Value` 批量赋值，且数据类型必须是 `tuple`（不能用 `list`）：**

```python
# 正确：一次 Range 调用写完
data = tuple(tuple(row) for row in rows_list)
sh.Range(sh.Cells(3, 1), sh.Cells(3 + len(data) - 1, len(data[0]))).Value = data
```

## 坑 6：`ClearContents` 会清掉公式

`sh.Range(...).ClearContents()` 清区域数据时，公式也一起没了。如果区域中有 COUNTIFS、XLOOKUP 等公式，清完后必须重新写入。

**两种避法：**
- 清区域时避开公式列，只清值列
- 清完后重新写回所有公式（用 `Cells(r, c).Formula = "=..."`）

## 坑 7：`ClearContents` 留空行影响公式和筛选

删除数据时只清内容不删行，会留下空行。空行会导致 COUNTIFS 统计错误、筛选出现空白项、XLOOKUP 命中空值。

**删行必须用 `EntireRow.Delete()`，不要用 `ClearContents`：**

```python
sh.Rows(63).Delete(Shift=-4161)   # xlUp，下方行上移
```

批量删多行时，**从后往前删**（行号大的先删），否则删一行后后面行号全变。

## 坑 8：`Range.Sort(OrderCustom=N)` 不生效，必须改用 `Sort` 对象

WPS 表格对 `Range.Sort(OrderCustom=N)` 的实现是**残缺的**：传任何值都不生效，也不报错。实测遍历 `OrderCustom=1~18`，排序结果完全一样（退化成固定顺序，自定义序列完全丢失）。

**正解：走 `Worksheet.Sort` 对象 + `SortFields`——这正是用户手工点"数据 → 排序"走的同一条代码路径：**

```python
so = sh.Sort
so.SortFields.Clear()
so.SortFields.Add(Key=sh.Cells(3, 关键字列), SortOn=0, Order=1,
                  CustomOrder="紧急,高,中,低")   # 自定义序列：逗号分隔字符串，或序列索引
so.SortFields.Add(Key=sh.Cells(3, 第二列), SortOn=0, Order=1)   # 第二级
so.SetRange(sh.Range(sh.Cells(3, 1), sh.Cells(末行, 末列)))
so.Header = 2      # 2=xlNo（排序区域不含表头）；区域含表头时传 1
so.Apply()
```

`CustomOrder` 传自定义序列字符串（逗号分隔），也可以传自定义序列的索引，两种都生效。

**第二级排序的陷阱**：如果第二关键字是"有值 / 空值"型字段，**空单元格在排序中永远排最后**，升序、降序、CustomOrder 都改不动它。此时：
- 业务上不要求该列先后顺序 → 直接排上就行，无需额外处理
- 确实要求空值排在前 → 只能临时加辅助列 `=IF(E3="",2,1)` 把空值转成数值再排，**用完立即删除**；且加列前必须先确认那一列确实是空的，别覆盖其他任务的数据

**不要为了排序往数据表加辅助列**：其他任务的最后一列很可能有值，加列会直接覆盖数据。

## 坑 9：sheet 名 COM 读出乱码

`wb.Sheets("汇总")` 按名字取 sheet 可能取不到——COM 读出的 sheet 名在某些环境下是乱码（编码问题），和用户在 WPS 界面看到的不一致。

**用序号访问，不要用名字：**

```python
sh = wb.Sheets.Item(1)   # 按 1-based 序号取，不依赖名字
# 如需确认 sheet 身份，读 A1 值或 UsedRange 内容来核对
```

## 坑 10：写完公式不自动算

写入 XLOOKUP、COUNTIFS 等公式后，WPS 可能不立即重算，读到的 `.Value` 是缓存的旧值。

**写完公式后调用 `app.Calculate()` 强制全表重算：**

```python
sh.Cells(r, 5).Formula = f"=COUNTIFS(清单!J:J,D{r})"
app.Calculate()   # 强制重算，之后读 .Value 才是新值
```

## 坑 11：逐格读写都慢，让数据在 WPS 内部流转（不进 Python）

不只是逐格**写**慢（坑 5），逐格**读**同样慢。数据量小时还好，数据量一大，把内容灌进 Python 内存再处理会非常慢。

**原则：Python 只发指令，数据全程留在 WPS 里。** 四种常用手法：

```python
# 手法1 剪贴板复制粘贴（筛选后搬运，数据不经 Python）
#   ⚠️ 必须「筛含表头、抄不含表头」，且 Copy 与 Paste 同会话，详见下方「手法 1 的四个硬限制」
src.Range("A1:I%d" % 末行).AutoFilter(Field=6, Criteria1="华东")   # 筛选范围必须含表头（A1 起）
vis = src.Range("A2:I%d" % 末行).SpecialCells(12)                 # 12 = xlCellTypeVisible，从数据首行起
vis.Copy()                                                      # 必须在同一脚本内 Copy
tgt.Range("A3").PasteSpecial(Paste=-4163)                        # -4163 = xlPasteValues，只贴值
app.CutCopyMode = False                                         # 立刻清虚线框
src.AutoFilterMode = False                                      # 用完取消筛选

# 手法2 批量写公式（不读数据，WPS 自动按相对引用调整行号）
sh.Range(sh.Cells(3, 7), sh.Cells(63, 7)).Formula = "=XLOOKUP(B3,索引!$A:$A,索引!$C:$C)"

# 手法3 整块左右/上下搬运
sh.Range("D1:H24").Copy()
sh.Range("K1:O24").PasteSpecial(Paste=-4163)

# 手法4 排序交给 SortFields（见坑 8），不要自己算顺序重写
```

#### 手法 1 的四个硬限制：筛含表头，抄不含表头

> 真实事故复盘产出：用旧版写法（`A2` 起筛 + `SpecialCells("A2:..")` 之外的变体）搬 60 行名单，结果 61 行里只有 46 个唯一值、15 行重复、14 行缺失，且清单数据区首行变成了表头文字。
>
> 排除"源端/目标端带筛选状态"（4 组受控对照全部 100% 正确，已证伪）后，定位到下面两个**组合生效**的静默错位条件。

```python
# sh = 源表, tgt = 目标表, fld = 筛选字段号(从1起), val = 筛选值, n = 应搬运行数
lrow = sh.Cells(sh.Rows.Count, 1).End(-4162).Row            # 源表末行

sh.Range("A1:I%d" % lrow).AutoFilter(Field=fld, Criteria1=val)  # ① 必须 A1 起（含表头）
vis = sh.Range("A2:I%d" % lrow).SpecialCells(12)                # ② 必须 A2 起（不含表头）
vis.Copy()                                                      # ③ 必须同一脚本内 Copy
tgt.Range("A3").PasteSpecial(Paste=-4103)                       # xlPasteAll
app.CutCopyMode = False                                         # ④ 立刻清虚线框

# ⑤ 必做：回读落点自检，全过才算成功
assert tgt.Cells(3, 1).Value not in ("序号", "姓名", "日期"), "落点被表头占据 → 已下移 1 行"
assert tgt.Cells(3, 2).Value == 首个应到值
assert tgt.Cells(2 + n, 2).Value == 末个应到值
assert tgt.Cells(3 + n, 2).Value in (None, ""), "末行下一行非空 → 溢出"
```

**铁律 ①：`AutoFilter` 范围必须含表头行（A1 起）**

AutoFilter 把 Range 的**第一行**当列标题行：永久可见、**永远不参与筛选**。若从 `A2` 起筛，第 2 行就成了列标题，无论它是什么值都会**无条件显示、无条件进入 SpecialCells 结果**。

实测（把第 2 行临时改成"华南"，筛"华东"）：

| 写法 | `Rows(2).Hidden` | `Area1` | 结论 |
|---|---|---|---|
| `Range("A2:I301").AutoFilter(6,"华东")` | `False` | `$A$2:$I$2` | 该行没被筛掉，被当成结果一起带走 ❌ |
| `Range("A1:I301").AutoFilter(6,"华东")` | `True` | — | 第 2 行被正确筛掉 ✅ |

**铁律 ②：`SpecialCells` 范围必须从数据首行起（不含表头）**

表头行因为"永久可见"会被 `SpecialCells(12)` 收入，与紧邻的首个可见数据行**合并成双行 Area**（如 `$A$1:$I$2`）。复制内容因此多 1 行 → 粘到 A3 后表头占了 A3、真实数据从 A4 起 → **整体下移 1 行，末尾溢出 1 行**。

实测对照（同 60 行、同目标表、粘贴起点 A3）：

| 写法 | `Area1` | 粘贴后 `A3` | 粘贴后末行 | 结论 |
|---|---|---|---|---|
| `SpecialCells("A1:I301")`（含表头） | `$A$1:$I$2` | `'序号'` | **A63** | 下移 1 行 ❌ |
| `SpecialCells("A2:I301")`（不含表头） | `$A$2:$I$2` | `'名002'` | **A62** | 落点正确 ✅ |

**注意**：两种写法的 `Areas.Count` 都是 60，**只看 Area 个数判断不出错位**，必须看 `Area1` 的地址跨度（见坑 41）。

**铁律 ③：`Copy()` 与 `PasteSpecial()` 必须在同一脚本内**

见坑 40：剪贴板与发出 Copy 的脚本进程绑定，跨脚本粘贴会静默贴空。

**铁律 ④：粘贴完必须回读落点，不能只看"没报错"**

判读经验：
- `A3` 出现表头文字 = 已下移 1 行
- 末行比预期多 1 = 复制内容多 1 行
- 末行下一行非空 = 溢出，目标表行数不够

**口诀：筛含表头，抄不含表头。A1 起筛，A2 起抄。**

可直接用 `scripts/wps_com_utils.py` 的 `filter_move(...)`，它把上面四条都包好了。

## 坑 12：贴数据前先校对表头

上游数据（别人发的表、系统导出）列结构可能变。**贴之前逐列对比源表和目标表的表头**，对不上就停下报告，不要闷头贴——错列比不贴更糟。

## 坑 13：清空重填时，公式列的行数要跟着数据走

数据变少时（如 61 行变 50 行），如果只清值列、公式列留着旧行数，会留下多余公式。**做法：整区清空（含公式列）→ 贴数据 → 按实际数据行数精确重写公式 → 末尾多余行整行 `Delete()`。**

```python
# 找到数据最后一行，删除其后的所有残留行
for r in range(used_last, data_last, -1):
    sh.Rows(r).Delete(Shift=-4161)
```

## 坑 14：动态数组（LET/FILTER）固化必须覆盖整个溢出区

LET、FILTER、UNIQUE、HSTACK 等动态数组函数，`.Formula` **只在左上角锚点格有值**，溢出到下面/右边的单元格读 `.Formula` 是空的。直接改锚点格会报"不能更改数组的某一部分"。

**正确做法**：`Range.Copy()` + `PasteSpecial(-4163)`（贴值）必须覆盖**整个溢出区域**，从锚点格到最后一行/最后一列，不能只贴锚点那一格。

```python
# 错误：只贴锚点
sh.Cells(2, 65).Copy(); sh.Cells(2, 65).PasteSpecial(Paste=-4163)   # 报错

# 正确：覆盖整个溢出区
last_row = sh.Cells(sh.Rows.Count, 65).End(-4162).Row
rng = sh.Range(sh.Cells(1, 65), sh.Cells(last_row, 66))
rng.Copy(); rng.PasteSpecial(Paste=-4163)
app.CutCopyMode = False
```

## 坑 15：`SpecialCells(12).EntireRow.Delete` 超多区域时**静默失败**

筛选后可见区域超过几千个时（例如 7220 个非连续可见行区域），
`sh.Range(sh.Rows(2), sh.Rows(last)).SpecialCells(12).EntireRow.Delete(Shift=-4161)`
会**不报错、也不删任何行**，行数纹丝不动。

**首选做法（= 用户手工法）**：筛选状态下直接对**连续行区域**删，WPS 会只删可见行，
等价于手工「选中第 2 行整行 → Ctrl+Shift+↓ → 删除」：

```python
sh.Rows("2:%d" % last).Delete(Shift=-4161)
```

**备用做法**：自己按标志列切出连续同值块，从下往上每 250 块 `app.Union(...)` 合成多区域 Range，
再一次性 `.Delete(Shift=-4161)`，每批用 `End(xlUp)` 复核最后行。

## 坑 16：`UsedRange.Rows.Count` 删行后会黏住旧值

删行后用 `UsedRange.Rows.Count` 核对行数不准——它可能还停留在删之前的数字，不会自动收缩。
**核行数必须用** `sh.Cells(sh.Rows.Count, col).End(-4162).Row`（xlUp）。

## 坑 17：大批量操作前先把计算模式切手动

删几万行、贴大量值、固化动态数组时，WPS 会边操作边重算，巨慢还容易卡死。
做法：

```python
calc_bak = app.Calculation
app.Calculation = -4135   # xlCalculationManual
try:
    ...   # 批量操作
finally:
    app.Calculation = calc_bak
```

## 坑 18：工作簿序号会漂移，每次操作前重新核对

操作过程中如果新建/关闭了别的工作簿，`Workbooks.Item(n)` 的序号会变，可能指向错的文件。
每次批量操作前，按工作簿名或 A1 特征值重新确认目标工作簿的序号。

## 坑 19：扫描文件时跳过 `~$` 锁文件

WPS 打开的文件，同目录会有 `~$文件名.xlsx` 的锁文件。按修改时间排序时它可能排最前面，
用 zipfile/openpyxl 去读会 Permission denied。**候选文件过滤必须加 `not f.startswith("~$")`**。

## 坑 20：筛选状态下整片 `ClearContents` 只清可见行

工作表处于筛选状态时，`sh.Range("M2:N53").ClearContents()` **只作用在可见行**上，被筛掉（隐藏）的行内容原样保留——看着"清了"，其实没清干净，后面统计就会多算。

**避法：先取消筛选再清（`sh.AutoFilterMode = False`），或改为逐格补清。**

清多个不连续区域可以一次写完，等价于手工 Ctrl 多选 + Del：

```python
sh.Range("M2:N53,R7:S22,T18,U52").ClearContents
```

## 坑 21：`Worksheet.Copy` 建副本会被 WPS 吞掉参数

用 WPS 原生"创建副本"搬表（表头、格式、公式会一起带过来）走 `Worksheet.Copy`。
但 WPS 对 `Copy` 的参数实现残缺：**传进去的位置/前后参数会被吞掉**，副本可能被丢进一个新建的"工作簿N"里，而不是你指定的位置。

**避法：换传参方式，或复制后显式把副本移到目标工作簿/位置再改名，搬完核对副本实际落在哪个工作簿。**

## 坑 22：单元格底色（`Interior.Color`）是 BGR 序，写完要回读校验

标色用 `Range.Interior.Color = <整数>`。**这个整数是 BGR 顺序**（不是 RGB），别把 BGR 值和视觉色的 RGB 十六进制混写：

```python
sh.Cells(r, c).Interior.Color = 3368703   # 0x3366FF（BGR 序）→ 视觉色 #FF6633（橙）
```

- 换算：视觉色 RGB → BGR 十进制 = R + G×256 + B×65536；写注释时别把 BGR 值标成 RGB 十六进制
- 同一工作簿里同一种语义色只用一个固定值，别两套混用

写完**必须回读 `Interior.Color` 比对**，值一致才算标色成功，不能凭"命令没报错"就认定成了。

## 坑 23：去外链——直接删 `[文件名]` 前缀会变 `#REF!`

跨工作簿粘贴/引用后，WPS 会把公式写成 `[某数据源.xlsx]Sheet1!A1` 这种**真外链**（取的是源工作簿的数）。
想把它变回本簿引用，**不能简单把 `[文件名]` 替换为空**——那样只会得到 `#REF!`，一批本来还能取数的公式直接废掉。

**做法：只有确认本簿存在同名 sheet 时才替换前缀；否则一律先停下跟用户确认怎么处置，不要闷头替换。**
确认安全后，可用内置查找替换一次性抹掉所有 `[文件名]` 前缀（实测一次能处理数百处）。

## 坑 24：任何写入都要回读校验后再 `Save()`

写值、写公式、标色之后，都**回读**确认真成了再 `Save()`：
- 公式回读 `.Formula`（公式串），不是 `.Value`（那是算出来的值）
- 颜色回读 `.Interior.Color`
- 值回读 `.Value` / `.Value2`

不要凭"命令没报错"就认为改成了。

## 坑 25：读也走挂载 COM，不要用 openpyxl 直读磁盘

读取同样挂载已开的 WPS 实例、走 COM 实时读（`sh.Range(...).Value`），**不要让 openpyxl 直接去读磁盘文件**——文件正被 WPS 独占时可能失败，也可能读到手改前的旧快照。

要读哪份，就让用户在 WPS 里开着哪份；**读完不要关用户的文件**，留给用户自己核对。

## 坑 26：逐格写会触发全表重算（不只是慢）

大表（成百上千公式）里逐格写，每写一格都可能触发一次全表重算——清 24 格 = 重算 24 遍，会非常慢。

**避法：改成一整次 `Range` 范围操作；真正的大批量先临时切手动计算（见坑 17），改完再切回并 `Calculate()` 一次。**

## 坑 27：业务数据里的"双值文本"套公式会 `#VALUE!`

有些表某格塞的是"双值文本"（一格写两个百分数，如 `12.93%/12.37%`）。这种格子**套进算术公式会直接 `#VALUE!`**。

**做法：需要参与计算的列，先和用户确认数值口径，把需要的数值单独取出、填成纯数字，不要拿双值文本格去算。**

## 坑 28：`Range.NumberFormat` 对多格区域只返回**单个字符串**，不能批量比对

`.Value` / `.Formula` 读多格区域返回的是 tuple of tuples，但 **`.NumberFormat` 对整片区域只返回一个字符串**（区域格式一致时是那个格式串，不一致时是 `None` / 混合），**不是逐格 tuple**。

拿它去跟逐格的 openpyxl 格式列表比对，会**大面积误报"格式不同"**（实测一次误报 1088 处）。

**做法：格式只能逐格读** `sh.Cells(r, c).NumberFormat` 再比对，不要指望一次 Range 调用拿到整片格式。

## 坑 29：COM 读数字统一成 double，跨源比对前必须归一化

WPS COM 读出来的数字统一是 **double**（单元格写 `25`，读出来是 `25.0`）；而 openpyxl 读同样内容可能是 **int**（`25`）。两者直接比会产生**大面积假差异**（"值源=25 / 主表=25.0"这种噪音），这是跨源核对"满屏不同"的常见根因。

**做法：跨源比对前先归一化**——

```python
def norm(v):
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)):
        return str(round(float(v), 6))
    return str(v).strip()
```

数字统一 `round(x, 6)` 再转 `str`（或都转 float），空值（`None` / `""` / NaN）统一成同一种表示。

## 坑 30：按名找簿/找表要容错（名字可能带 `\xa0`、全角空格）

WPS 里工作簿 / sheet 名常夹带**不换行空格 `\xa0`**、全角空格或首尾空白，界面看着一样，但**全等匹配会静默找不到**。

**做法：用 `in` / `startswith` 这类包含匹配，或先 `strip()` + 把 `\xa0` / 全角空格规整后再比。**
坑 18 讲的是"序号会漂移"，这里讲的是"名字匹配不上"，两类问题都要防。

## 坑 31：写跨表公式前先 dump 真实 sheet 名（含空格要加单引号）

坑 9 说"名字乱码时用序号访问"，那说的是**通过 COM 定位 sheet**。但**写跨表公式**（如 `=SUM(BU!S10:S13)`）时必须用**真实 sheet 名**——名字里有空格或特殊字符还要加英文单引号：`=SUM('某 表'!S10:S13)`。

**做法：写公式前先把目标 sheet 的真实名字 dump 出来核对再用**，别凭记忆或界面显示的名字硬写。这是和坑 9 互补的另一类场景。

## 坑 32（省 token 的读法）：批量取主体 → Python 内过滤比对 → 只回读结论

整表 `dump` 进上下文极耗 token。**推荐：用一次 `Range.Value` 把主体数据批量取到 Python，在 Python 里过滤/比对，只把最终结论写进一个小文件再读回来**，不要让整张表的内容进上下文。

## 坑 33：整块 `Copy + PasteSpecial` 时，绝对引用不会随粘贴偏移

**现象：** 把做好的表格块（如 R5:R32）整块复制到 R36:R63，`=E7/D7` 这类相对引用会自动变成 `=E38/D38`，但 `=RANK(F7,$F$7:$F$21)` 里的 `$F$7:$F$21` **纹丝不动**，结果全表 `#N/A`，COM 读 `.Value` 是整数 `-2146826246`。

**根因：** 复制粘贴只调整相对引用，`$` 锁定的绝对引用永远不变。块内一旦有「引用本块内区域的绝对引用」（排名、占比、条件统计），整块复制必然错位。

**正解：** 粘贴后逐列检查含 `$` 的公式，按行号偏移手工重写：

```python
# 块1 在 R7:R21，块2 在 R38:R52，偏移 +31
for r in range(38, 53):
    sh.Cells(r, 7).Formula = '=RANK(F{0},$F$38:$F$52)'.format(r)

# 多区域联合引用同理
for r in range(55, 62):
    sh.Cells(r, 7).Formula = '=RANK(F{0},($F$38:$F$44,$F$46:$F$52,$F$55:$F$61))'.format(r)
```

**验收：** 粘贴后立刻扫目标区 `.Text`，以 `#` 开头的都要查（见坑 37）。

**补充：** `-2146826246` = VBA 域错误码，等价 `#N/A`。看到这个数字先查公式引用区域，不要以为是数据问题。

## 坑 34：设 `WrapText = True` 会把行高自动撑大

设 `WrapText=True` 时 WPS 会按内容长度自动调行高，并覆盖原有行高（实测 77 → 409.5，整张表被撑得很难看）。

**正解：先设 `WrapText`，再显式设回 `RowHeight`**（顺序反了会被再次覆盖）：

```python
sh.Cells(63, 3).WrapText = True
sh.Cells(63, 13).WrapText = True
sh.Rows(63).RowHeight = sh.Rows(32).RowHeight   # 取源块的行高
```

## 坑 35：PowerShell 内联 `python -c` 时，公式里的 `$` 会被插值

```powershell
# 错：$F 被 PowerShell 当变量，报 InvalidVariableReferenceWithDrive，或公式被吃掉
python -c "sh.Cells(r,7).Formula='=RANK(F%d,$F$38:$F$52)'%r"
```

**正解：凡是要写含 `$` 的 Excel 公式，一律写成 `.py` 文件再执行**，不要用 `python -c` 内联。`\$` 是 bash 的转义写法，PowerShell 不认。

## 坑 36：`RPC_E_CALL_REJECTED (-2147418111)` 必须加重试包装

**现象：** 长时间连续操作时，某次读 sheet / 读单元格突然报 `com_error: (-2147418111, '被呼叫方拒绝接收呼叫。')`，脚本中断，前面的写入还只在内存里。

**根因：** WPS 正在处理上一条指令或用户正在操作，COM 通道临时忙，**是瞬时的**，隔几百毫秒重试即可。

**正解：所有 COM 调用套一层重试，不要裸调。**

```python
def rtry(fn, n=15, w=0.7):
    for i in range(n):
        try:
            return fn()
        except Exception:
            if i == n - 1:
                raise
            time.sleep(w)
```

重试对**读**绝对安全；对**写**要注意幂等性（`Cells.Value = x` 幂等，`Rows.Delete()` 不幂等，删行的重试要放外层先判断是否已删）。可直接用 `scripts/wps_com_utils.py` 的 `rtry`。

## 坑 37：批量找错误值，扫 `.Text` 而不是 `.Value`

`.Value` 读到的是 `-2146826246` 这类整数，看不出是什么错；**`.Text` 会返回 `#N/A`、`#VALUE!`、`#DIV/0!`、`#REF!`**，判断以 `#` 开头即可。

```python
# 整块批量读（一次 COM 往返），判断放在 python 里 —— 见坑 44
rng = sh.Range(sh.Cells(r1, c1), sh.Cells(r2, c2))
vals = rtry(lambda: rng.Text)          # 显示文本：错误值是 '#N/A' 这类字符串
if not isinstance(vals, tuple):
    vals = ((vals,),)
bad = []
for i, row in enumerate(vals):
    if not isinstance(row, tuple):
        row = (row,)
    for j, t in enumerate(row):
        if isinstance(t, str) and t.startswith('#'):
            bad.append((r1 + i, c1 + j, t))
```

> ⚠️ 逐格扫描（`Cells(r,c).Text` 循环）只适合几百格的小区域。区域一上万格就会拖到几分钟，见坑 44：一律改成整块批量读。

| `.Value` 整数 | 含义 |
|---|---|
| `-2146826246` | `#N/A` |
| `-2146826281` | `#VALUE!` |
| `-2146826289` | `#DIV/0!` |
| `-2146826273` | `#REF!` |
| `-2146826265` | `#NAME?` |

## 坑 38：按名找工作簿返回 `None` 必须先判空

用户中途关掉某个工作簿是常态，`wb_by()` 找不到会返回 `None`，下一行 `.Sheets` 就 `AttributeError: 'NoneType' object has no attribute 'Sheets'`。

**正解：判空 + 明确报错 + 准备降级路径；动手前先列出当前打开清单。**

```python
w = rtry(lambda: wb_by(app, '台账'))
if w is None:
    print('目标工作簿未打开，改用其他数据源')
    # 降级：从别的 sheet 取数

for i in range(1, app.Workbooks.Count + 1):
    w = app.Workbooks(i)
    print(i, w.Name, 'Saved=', w.Saved)
```

## 坑 39：业务口径不要自己按明细重算，先找现成台账 sheet

**现象：** 按明细表的「负责人」字段 + 明细行自己重算某项考核指标，得到的人数、达标率与用户历史口径全对不上。

**根因：** 明细里的「负责人/经办人」字段混着大量非考核对象（协作岗、外包岗、管理岗等）；考核名单是**单独维护**的，自己按明细聚合等于悄悄换了口径。

**正解：先扫一遍所有 sheet 名和行数，找现成的考核汇总表。**

```python
for i in range(1, wb.Sheets.Count + 1):
    print(i, wb.Sheets(i).Name, wb.Sheets(i).UsedRange.Rows.Count)
```

实战中正是这样发现工作簿里已有算好的汇总表（行数 = 表头行数 + 应考核人数），直接读数，与历史口径完全吻合。

**通用原则：** 涉及「考核 / 排名」这类有固定口径的指标，工作簿里大概率已有算好的表；**先找台账/索引/汇总 sheet，找不到再问用户**，不要默认按明细字段聚合。

**附带：** 遇到「分母为 0」这类口径细节（如 0/0 算不算达标），不同业务有不同约定，先问用户口径，不要自行假设。

## 坑 40：`CutCopyMode` 虚线框「看起来还在，实际已失效」——跨脚本粘贴会静默贴空

**现象：** 脚本 A 里 `Copy()` 后没有清虚线框（屏幕上虚线框还在、`CutCopyMode=1`）；脚本 B（新进程 / 新 COM 会话）里直接 `PasteSpecial` → **什么都没贴进去、不报错、不抛异常**。

**实测：**
- 脚本 B 首次运行：目标列全 `None`，末个非空行停在表头行（`A3='序号'`）
- 同脚本内补一次 `vis.Copy()` 后立刻正常：`B3='名002'`、`B4='名007'`、末行正确到 A62

**原因：** 剪贴板内容与发出 `Copy` 的脚本进程绑定，脚本退出即失效；**但界面上的虚线框不会自动消失**，视觉上骗人，很容易误判"剪贴板还在"。

**对策：**
1. 粘贴前必须在**同一脚本内**重新 `Copy()`，绝不能指望上一个脚本留下的剪贴板
2. 粘贴完成后立即 `app.CutCopyMode = False`
3. "没生效"的信号：`CutCopyMode` 还是 1，但目标区一个字都没多

## 坑 41：判断「复制了几行」不能看 `Areas.Count`

`SpecialCells(12).Areas.Count = 60` 不代表 60 行——第一个 Area 可能是双行，真实复制行数 = 各 Area 跨度之和。

实测：`Areas.Count = 60`，但 `Area1 = $A$1:$I$2`（2 行）+ 其余 59 个单行 = **62 行**。

**对策：**

```python
total = 0
for i in range(1, vis.Areas.Count + 1):
    total += vis.Areas.Item(i).Rows.Count
print(vis.Areas.Item(1).Address)     # 一定要打 Area1 完整地址，不要只数个数
assert total == 预期行数, "复制行数不符，停下查，不要继续粘贴"
```

## 坑 42（方法论）：复现 / 演示前必须按**真实文件形状**构造数据

**教训：** 做一次筛选搬运事故的复现时，我构造的演示簿是 `A1 表头 / A2 空行 / A3 起数据`，而真实源表是 `A1 表头 / A2 就是数据行、无空行`。因为演示簿多了一个空行，从 A2 起筛时 A2 成列标题、与首个数据行合并成双行 Area，于是得出"**空行导致下移**"的错误结论，被用户连问两次才纠正。

**规则：做任何复现 / 演示 / 受控实验前，先只读核对真实文件——**

1. 表头在第几行
2. 数据从第几行起
3. 中间有没有空行 / 合并单元格 / 隐藏行 / 隐藏列
4. 末行行号、末列列号
5. 是否有辅助统计块（如源表右侧还有备注与统计列）

**为什么必须守：** 正确结论（表头行被 `SpecialCells` 收入）和错误结论（空行被收入）**外在表现完全相同**——都是 `$A$1:$I$2` 这类双行 Area、都是下移 1 行。只有回到真实形状才分得清。

**推论纪律：** 没实测过的解释不要写进结论；已被数据推翻的结论必须显式撤回，不能留在技能里。

## 坑 43：工作簿名、sheet 顺序都不可靠

| 现象 | 实测 | 对策 |
|---|---|---|
| `Workbook.Name = "xxx"` 赋值 | **不真生效**：赋值后立即读回是新名，跨脚本读回又变回默认名"工作簿N" | 定位工作簿**按 sheet 名判断**，不要按簿名 |
| `Sheets.Add()` 的位置 | 新 sheet 被插到**活动 sheet 之前**，`Item(1)` / `Item(2)` 顺序会变 | 不按序号假定顺序，按名字取 |
| `finally` 里读 `wb.Name` | 可能抛 `com_error`，导致后面的还原逻辑**全部跳过**（曾造成测试簿残留 + `DisplayAlerts=False` 没还原） | 先把簿名存进局部变量，还原逻辑放在最外层 finally 且不依赖任何 COM 读 |
| `et.Application` | 本机报"无效的类字符串" | WPS 抢先版表格用 `ket.Application` |

## 坑 44：COM 调用次数本身就是性能瓶颈——禁止逐格读写，批量读 + 手动计算

**现象：** 一次例行更新脚本跑了好几分钟，业务逻辑其实很简单（贴一块数据、修几条公式、排一次序）。复盘确认，时间几乎全花在「读单元格」和「重算公式」两件事上。

**根因一：逐格 COM 读取 = 十几万次跨进程 RPC**

```python
# 反面写法：一个格一次调用
for r in range(r1, r2 + 1):
    for c in range(c1, c2 + 1):
        t = sh.Cells(r, c).Text          # ← 每格一次 COM 往返
```

本次量级：一张 1788 行 × 64 列的主表 ≈ 11.4 万次、一张 1612 × 17 的表 ≈ 2.7 万次，五张表合计约 **14.7 万次**。每次 `Cells().Text` 都是一趟 WPS RPC，哪怕按 1ms 算也要两分半，实测更慢。

**根因二：`app.Calculate()` 全量重算**

公式列大量用**整列引用**（`XLOOKUP` 扫其他 sheet 的整列、或跨工作簿外链），行数一上来每次重算就是百万级扫描；再叠加多 sheet 的 COUNTIFS 联动，单次 `Calculate` 就很沉。更要命的是**删行、贴数、改公式期间若保持自动计算，会被反复触发**。

**正解 (a)：整块批量读写，判断放到 Python 里**

```python
# 一次调用把整块取回
rng = sh.Range(sh.Cells(r1, c1), sh.Cells(r2, c2))
vals = rtry(lambda: rng.Text)          # 显示文本，错误值为 '#N/A' 这类字符串
if not isinstance(vals, tuple):
    vals = ((vals,),)
bad = []
for i, row in enumerate(vals):
    if not isinstance(row, tuple):
        row = (row,)
    for j, t in enumerate(row):
        if isinstance(t, str) and t.startswith('#'):
            bad.append((r1 + i, c1 + j, t))
```

同一数量级的数据，逐格读与整块读相差**几百倍**；本次扫描改成整块读后，主表从数分钟降到秒级。

**正解 (b)：写入期间切手动计算，全部改完再算一次**

```python
calc_bak = app.Calculation
app.Calculation = -4135                # xlCalculationManual
try:
    # 删行 / 贴数 / 改公式 / 排序 … 全部在这里做
    pass
finally:
    app.Calculation = calc_bak         # 恢复自动
app.Calculate()                        # 最后统一算一次
```

**动手前先估「预计 COM 调用次数」：** 几百次以内随便写；上万次必须批量；十万次以上必然卡几分钟，别写。

**注意：** 批量 `.Value` 拿的是计算值，错误显示为整数错误码（如 `-2146826246`）；批量 `.Text` 拿的是显示文本，错误是 `#N/A` 这种字符串，判错更方便。若某块区域批量 `.Text` 返回的不是二维数组，按行列自适应展开，或退回 `.Value` + 坑 37 的错误码表。

**本类任务的重算压力来源（写脚本前先看，决定要不要切手动计算）：**

- 整列引用的 `XLOOKUP`（本表 → 其他 sheet 的整列，或跨工作簿外链）
- 整列引用的 `COUNTIFS`（如 `AR:AR` × `BL:BL`）
- `LET` / `RIGHT` / `XLOOKUP` 组合列
- 多张表公式互相联动时，任一表变动都会触发全链重算

**附：验收 / 自检脚本同样适用（2026-11-08 实测）**

验收脚本常被写成"顺手扫一下全表求安心"，扫的范围往往比写入区更大，逐格 `Text` + `Formula` 双扫尤其致命：本次 t77 扫 20 万格跑了 3~5 分钟，用户直接反馈"不允许有这么长时间运行的脚本"。同样内容整块版 1.1 秒。

- 验收一律**整块取值 + Python 内存遍历**，没有例外
- 错误值判定与坑 37 配合：整块 `.Text` 一次拿显示文本，用 `startswith('#')` 判错（`.Value` 拿到的是整数错误码，判不出 `#`）
- **只扫改动区**，不扫历史原始表（原始表本身就带 `#N/A` / `#CALC!`，扫了既判不了对错也不在改动范围）
- **`####` 是列宽不足，不是错误**：`set(x) == {'#'}` 要单独归类，别混报

## 坑 51（全局最高危）：筛选后 `Selection.Delete` 删的是「可见行」，不是「未命中行」

**现象：** 4.5 万行的清单，要删掉某列值为 `NN` 的 43859 行，只留 `YY / YN / NY` 的 1862 行。

```python
# 错！筛的是"要保留的行"
crit = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, ["YY", "YN", "NY"])
rngAll.AutoFilter(44, crit, 7)
s.Rows("2:%d" % last).Select()
app.Selection.Delete(-4162)
```

结果：**保留的 1822 行被删光，留下 43859 行全是 NN**，正好删反，且撤不回来。

**根因：** `Selection.Delete` 只作用于**可见（未被筛选隐藏）的行**；`AutoFilter(field, crit)` 让 `crit` 命中的行**变成可见**。所以：

> **筛什么，就删什么。** 筛"要留的"再 Delete = 把要留的删光。

**正解：** 筛"要删的行"，让它可见，再删可见行。

```python
# 对：筛"要删的行" NN，让它可见，再删可见行
s.Range(s.Cells(1, 1), s.Cells(last, lastCol)).AutoFilter(44, "NN")

# 先数可见行，确认数量对不对（xlCellTypeVisible = 12，Subtotal 103 = COUNTA）
vis = app.WorksheetFunction.Subtotal(
    103, s.Range(s.Cells(2, 44), s.Cells(last, 44)).SpecialCells(12))
assert vis == expect_delete_n, "可见行数 %d 与预期 %d 不符，先停手" % (vis, expect_delete_n)

s.Rows("2:%d" % last).Select()
app.Selection.Delete(-4162)          # 43859 行实测 135 秒
```

**配套铁律：删之前一定先 `Subtotal` 数可见行。** 数出来对不上就**不要执行 `Delete`**。几万行整块删除耗时上百秒，且没有可靠的撤销。

**附：`app.Undo()` 不能用来救大批量 Delete。** 删错后连撤 3 次，工作表被撤成只剩表头（末行 = 1），比删错更糟——WPS 对几万行整块删除的 Undo 栈不可靠。

唯一可靠的兜底（前提：**删错后还没 `Save()`**）：

```python
full = wb.FullName
wb.Close(SaveChanges=False)          # 约 4.4s，丢弃内存改动
wb = app.Workbooks.Open(full)        # 约 64.7s，80MB 文件回到磁盘版
```

代价约 65 秒，远比重算便宜。但前提是磁盘文件是干净的——一旦中途 `Save()` 过，这条路就断了。

> 与坑 20 是同一机制的两个面孔：坑 20 是"筛选态下 `ClearContents` 只清可见行"，本坑是"筛选态下 `Delete` 只删可见行"。凡是**筛选 + 批量改动**，先问自己"现在可见的是我要动的，还是我要留的"。

## 坑 52：WPS 里 `Range.Address` 是**属性**，不是方法

```python
rng.Address(0, 0)      # TypeError: 'str' object is not callable
rng.Address            # 对，直接取
```

写惯了 Excel VBA 的 `Address(RowAbsolute, ColumnAbsolute)` 会踩这个坑：WPS 返回的 `.Address` 已经是纯字符串，不接受任何参数。

## 坑 53：Python 里没有 VBA 的 `Array()`，多条件 AutoFilter 要用 `VARIANT`

```python
# 错：NameError: name 'Array' is not defined
crit = Array("YY", "YN", "NY")

# 对
import pythoncom
from win32com.client import VARIANT
crit = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, ["YY", "YN", "NY"])
rng.AutoFilter(44, crit, 7)     # 7 = xlFilterValues
```

单条件直接传字符串即可：`rng.AutoFilter(44, "NN")`。多条件漏了 `7`（xlFilterValues）会退化成按单个值筛。

## 坑 54：`Select` / `Delete` 前必须先激活「工作簿 + 工作表」

多簿同时打开时，对**非活动簿**操作 `Selection` 会报：

```
com_error(-2147352567, '发生意外。', ...)
```

正解：

```python
wb.Activate()
sh.Activate()
sh.Rows("2:%d" % last).Select()
app.Selection.Delete(-4162)
```

> **这是"勿扰模式"的唯一例外。** 走 `Selection` 的整行删除没法完全避开 `Activate`：本步骤会把目标窗口顶到前台，做完把 `CutCopyMode = 0` 恢复。执行前要**主动告知用户"这一步会短暂抢焦点"**，不要默默破坏勿扰承诺。

## 坑 55：`Sheets.Item(n)` 是按**当前簿**取的，跨簿会直接报错

同一 WPS 实例下开着两个工作簿：工作簿 A 13 张 sheet、工作簿 B 3 张 sheet。想读"第 9 张表"却对工作簿 B 执行 `wb.Sheets.Item(9)`：

```
com_error(-2147352567, '发生意外。', (0, None, None, None, 0, -2147352565), None)
```

报错信息**看不出是"没有第 9 张表"**，只会得到一句"发生意外"，很容易往别处排查。

防御写法：**按名字定位工作簿，并把 sheet 名录打出来再按序号取。**

```python
wb = None
for i in range(1, app.Workbooks.Count + 1):
    w = app.Workbooks.Item(i)
    if "清单分析" in w.Name:          # 按名字定位，不按序号
        wb = w; break
assert wb is not None, "目标工作簿没打开"

print(wb.Name, wb.Sheets.Count)      # 先打印，确认表数对不对
for i in range(1, wb.Sheets.Count + 1):
    print(i, wb.Sheets.Item(i).Name)  # 把 sheet 名录打出来
s9 = wb.Sheets.Item(9)
```

> 与坑 18（簿序号漂移）、坑 43（簿名/sheet 顺序不可靠）同族：**序号只在"刚打印出来核对过"的那一瞬间可信。**

## 坑 56：`UsedRange` 会崩，定点 `Range` 反而正常

```python
ur = s9.UsedRange
ur.Address          # com_error -2147352567
ur.Value            # 同样崩

mat = s9.Range("A1:AA93").Value     # 正常，0.4 秒读完 93×27
```

另一张表单格读到第 64 行（`UsedRange` 只到 63）时也崩：`s1.Cells(64, c).Value` → `com_error -2147352567`。

**建议：**

- 已知形状时**一律用定点 `Range("A1:AA93").Value` 整块读**，不要用 `UsedRange` 探形状
- 形状未知时先读 `UsedRange.Address`，崩了就改成"读 `A1:AA200` 一大片再过滤空行"
- 逐格读兜底必须 per-cell `try/except`，否则一格崩全脚本
- 整块读比逐格读快几十倍（93×27：整块 0.04 秒 vs 逐格数秒）

> 补充坑 16（`UsedRange.Rows.Count` 删行后黏旧值）：`UsedRange` 不只是"不准"，还可能**直接崩**。

## 坑 57：误关外部链接源文件 → 整列 `#REF!`，公式本身没坏

**现象：** 某列 110 个格变成 `#REF!`（COM 读回来是 `-2146826273`），但公式原文没变：

```
=COUNTIFS('D:\...\[索引表.xlsx]Sheet1'!$H:$H, C2, ...)
```

**根因：** 前一步"整理桌面"时把 `索引表.xlsx` 关掉了。**跨簿引用一旦源簿不在，WPS 重算就返回 `#REF!`，公式文本不会被改写。**

**修复（不用改任何公式）：**

```python
IDXPATH = r"D:\...\索引表.xlsx"
wbi = app.Workbooks.Open(IDXPATH, UpdateLinks=3)   # 3 = xlUpdateLinksAlways
app.Calculation = -4105
app.CalculateFull()
# 该列立即恢复，整表错误归零
```

**铁律：** 挂载式编辑时**只动自己的目标簿**。用户其他打开的工作簿，一个都不关、一个都不保存。关别人的簿 = 给自己埋 `#REF!`。

> 与坑 23（去外链时直接删 `[文件名]` 前缀会变 `#REF!`）的区别：坑 23 是**改公式**改坏的，本坑是**关源文件**关坏的，修复方式完全不同（后者只需重新打开源簿）。

## 坑 58：整块 `PasteSpecial(-4163)` 转值前，先分清「上级下发值」和「本级活公式」

**现象：** 一张表左右两套口径拼在一起——右侧 P~X / S~AA 是**上级下发的固定数**（本来就是值），左侧 A~N 是**本级活公式**（要跟着新数据重算）。一次性把 `A1:AA93` 整块转成值，左侧活公式也一起没了：表看着没错，但失去可追溯性，下次换期没法自动重算。

**正确做法：** 先 dump 公式分布矩阵定位边界，再分段处理。

```python
def rowmask(sh, r, c1, c2):
    return "".join("1" if str(sh.Cells(r, c).Formula).startswith("=") else "0"
                   for c in range(c1, c2 + 1))

for r in range(1, 94):
    print(r, rowmask(s9, r, 1, 14))     # 一眼看出哪几行是公式、哪几行是值
```

实测分布（左侧 A~N）：上级下发层级 r3~r18 / r36~r51 / r68~r83 公式格 0 / 224（已固定，转值无影响）；本级计算层级 r19~r28 / r52~r61 / r84~r93 公式格 83 / 77 / 105（**必须保留公式**）。于是只对三段上级下发层级做 `Copy + PasteSpecial(-4163)`，本级计算层级原样不动。

**附加发现：口径已经限定的公式，固定不固定结果一样。** 若公式条件里本身就带"限定某单位"的条件，无论主表里有没有其他单位的行，结果都不变，重算前后签名完全一致。这说明"固定成值"只是失去可追溯性，不会改变数字——这种情况正确选择永远是**保留公式**。

## 坑 59：`SaveAs` 不会污染源模板，但必须前后比对 size + mtime 才算证明

```python
st0 = os.stat(TPL)                                  # 另存前
wb.SaveAs(NEW_PATH, 51)                             # 51 = xlOpenXMLWorkbook
st1 = os.stat(TPL)                                  # 另存后
assert st1.st_size == st0.st_size and st1.st_mtime == st0.st_mtime
```

要点：

1. **`SaveAs` 只是把当前工作簿另指到新文件，源模板磁盘文件一个字节都不会变**（前提：从未对源文件 `Save()`）。80MB 文件 SaveAs 仅 6.3 秒。
2. **另存前必须先 `os.path.exists(NEW_PATH)` 判空**，存在就停手——`DisplayAlerts=False` 时 WPS 会静默覆盖，不会给你提示。
3. 一定要传 `FileFormat=51`，否则可能被存成 WPS 的 `.et`。
4. 另存后当前窗口指向新文件，**原模板窗口消失**，用户要知道"模板还得重新打开"，必须在汇报里说清楚。
5. 想要"副本落盘、当前簿仍指原文件"，用 `wb.SaveCopyAs(path)`；但它对超大文件的兼容性不如 `SaveAs`，非必要不换。

> 这条是对「五条铁律 4：只动目标文档」的边界说明：**禁的是对别人的文档 `SaveAs` / `Close`**；对目标文档另存为新文件是允许的，但要满足上面 5 条。

## 坑 60：`app.Calculate()` 只算脏区，全量重算要 `CalculateFull()`

换过数据、贴过值之后：

```python
app.Calculate()        # 可能报"完成 0.0s"，实际什么都没算
app.CalculateFull()    # 5.8s，才是真的全量重算
```

判断依据：`Calculate()` 返回 0.0s 基本等于没算。**只要本轮动过主表行数或大面积区域，收尾一律用 `CalculateFull()`**，再扫错误值。

> 补充坑 10（写完公式不自动算）与坑 17（大批量切手动计算）：那条讲"要不要算"，这条讲"算得够不够全"。

## 坑 61：错误值要按「比例」对照基线，不能要求归零

主表 `#N/A` 是固有现象：全量版约 4.5 万行里 98% 是 `#N/A`；筛到 1800 多行后是 99%。**比例正常就不是错误**，盲目清空会破坏公式。

不开 WPS 也能做纯净基线（不占 COM、不改任何状态）：

```python
import zipfile
z = zipfile.ZipFile(xlsx_path)
txt = z.read("xl/worksheets/sheet1.xml").decode("utf-8", "replace")
n_na = txt.count(">#N/A<")
n_ref = txt.count(">#REF!<")
```

用途：另存前后**对磁盘文件做对照**，比重新打开 WPS 读一遍更快、更硬。

> 这条修正了本技能早期收尾清单里"无 `#` 错误值"的绝对化写法：正确判据是**错误值数量/比例与基线一致**，只有比例突变（如 `#REF!` 从 0 变 110）才是真故障（见坑 57）。


## 坑 62：`UsedRange` 可能是**整列**，直接 `.Value` 会取回上千万格

### 现象

`UsedRange.Address` 返回 `$A:$AF`——看着像 32 列，实际是 **1048576 行 × 32 列 = 3355 万格**。

验收脚本里最顺手的那种写法 `scan(sh, sh.UsedRange.Address)` 会一次性取回 3355 万个 `None`：整个脚本 23 秒，其中 22 秒全花在这**一次** `.Value` 调用上，内存瞬间飙到 GB 级。改成有界地址后 **0.8 秒**，快 28 倍。

### 根因

该表 P:AE 是 `UNIQUE` / `FILTER` 的动态数组溢出区。WPS 对含动态数组、或曾整列套过格式的 sheet，会把 `UsedRange` 判到**整列**，`UsedRange.Rows.Count` 直接返回 `1048576`。

**`UsedRange` 不等于"有数据的范围"**——与坑 16（黏旧值）、坑 56（直接崩）同族，是同一个不可信边界的不同失效形态。

### 正解：取值前先量行数，超阈值截断

```python
def bounded(sh, max_rows=3000):
    """返回有界扫描地址。UsedRange 可能是整列，必须截断。"""
    ur = sh.UsedRange
    r1, c1 = ur.Row, ur.Column
    n, nc = ur.Rows.Count, ur.Columns.Count
    n2 = min(n, max_rows)
    rng = sh.Range(sh.Cells(r1, c1), sh.Cells(r1 + n2 - 1, c1 + nc - 1))
    return rng.Address, n, n2          # 原始行数一并返回，便于汇报"仅扫前 N 行"
```

判断口诀：**地址里出现 `$A:$X` 这种"整列"形态（列字母前没有行号），一律先 `bounded`。**

### 配套规则

- **扫描地址一律显式写死**（如 `"A1:CI47"`）。`UsedRange.Address` 既可能偏大（整列），也可能偏小（漏掉末尾格式区）
- `bounded` 自己也在读 `UsedRange`，**必须 try/except 兜底**：崩了就退回"读一大片再过滤空行"（见坑 56）
- 截断后要在汇报里说明"仅扫前 N 行"，别让人误以为全表都验过

## 坑 63：示例代码即规范，示例写错等于规则作废

> 2026-11-10 事故，同类第 4 次（2026-10-12 / 10-19 / 10-21 / 11-10）

**现象**：SKILL.md「标准流程 — 表格」的示例写的是裸备份还原（先取原值、再赋 `False`、结尾再还原），没有 `try/finally`，也没用 `scripts/wps_bulk.py` 的 `State`。执行脚本整段照抄，中途那行赋值抛 `com_error -2147352567`，**还原那行永远执行不到**：`DisplayAlerts` 挂在 `False` 约 2 小时，主人关闭表格时不再提示保存；同一脚本还没判 `wb.Saved` 就 `wb.Save()`，当时 6 个工作簿里 4 个 `Saved=False`，有静默丢失风险。发现方式是主人质疑「未保存的表格关闭没有检查，又出现没恢复状态的脚本？」。

**根因**：不是规则缺失，是**示例代码与规则互相矛盾**。铁律、强制规则 A/B/C 写在别处，示例在另一处，两者分家；**执行者会跟着代码走，不会跟着规则条走**——尤其当示例更短、更像「能直接跑」的时候。

**正确做法**：

1. 技能里所有「备份 → 改 → 还原」的示例一律写成 `with W.State(app):`，**不许出现手写备份变量**。示例必须自带异常兜底，因为示例会被整段照抄
2. 手写 app 开关一律视为违规，由 `scripts/lint_com.py` 的 **R6** 直接判失败（不是警告）；出现 `wb.Save()` / `SaveAs` 却全文无 `check(` / `assert_clean(` 的，**R7** 判失败
3. 动工作簿前先 `W.guard_saved(wb)` 读 `Saved`，为 `False` 说明用户有未保存改动，**先问，不许直接 `Save()`**
4. 收尾必须 `W.assert_clean(app)` + `W.unsaved_books(app)` 清点，两项不过**不许向用户报完成**

**推广到改技能本身**：每次改技能先自查一遍「示例区里有没有比规则更省事的写法」。**只要示例能抄出一个更短但不合规的版本，规则就等于不存在。**

> **2026-11-30 复发（第 2 次，这次错在「示例与真实签名不一致」）**：坑 80 的示例写了两行根本跑不通的代码——
> `W.read(tgt_sh, "B2:M3000", master=True)`，可 `read()` 只有 `(sh, addr)` 两个参数，照抄直接 `TypeError`；
> `assert d == 0`，可 `W.diff()` 返回的是 `[(行, 列, a, b), ...]` 列表，判 `== 0` 永远挂，应该是 `assert d == []`。
> **教训**：写完示例必须回头对一遍函数签名（参数名、参数个数）和返回类型（列表 / 数字 / tuple），
> 别凭记忆写。核的方法很简单：`grep "^def " scripts/wps_bulk.py` 看真签名，再逐个参数对。

---

## 坑 64：数据条「实心 / 渐变」在 WPS 里与 Excel 文档相反

**现象**：要求把某个数值列的渐变数据条改成实心进度条。按 Excel 文档 `XlDataBarFillType`（`0=xlDataBarFillGradient`、`1=xlDataBarFillSolid`）把 `FormatCondition.BarFillType` 从 0 改成 1，**回读确认等于 1**，WPS 界面反而从实心变成了渐变。另外数据条在单元格中间画了一条竖轴，不像进度条。

**根因**：WPS 表格（实测 12.1.0.29158）的 `BarFillType` 取值与 Excel 文档**相反**：**0 = 实心**、**1 = 渐变**。且 `AxisPosition` 默认 3（`xlDataBarAxisAutomatic`）会画中轴，要设 **2（`xlDataBarAxisNone`）** 才是从左侧起的进度条。**回读值只能证明赋值成功，不能证明渲染效果**——存的是 0/1 这个数，怎么画由 WPS 自己决定。

**正确写法**：用 `W.databar_solid(sh, addr)`，一行搞定（内部把 `BarFillType` 设 0、`AxisPosition` 设 2）：

```python
n = W.databar_solid(sh, "D1:H24")     # 返回命中的数据条个数
W.export_png(sh, "D1:H24", png)       # 导 PNG 肉眼核验
```

**验证**：必须导 PNG 用眼睛看是不是纯色实心（`export_png` 内部 `CopyPicture + Chart.Export`，临时图表对象在 `finally` 里 `Delete()`；忘了删用户表上会多一个空图表）。

---

## 坑 65：`attach()` 成功、`Windows.Count` 正常，但工作簿属性全失

> 2026-11-13，在填一张业务台账。et.exe 单实例、16 个工作簿、无 EXCEL.EXE 进程。

**现象**：

```
app.Name='Microsoft Excel'  Version='12.0'
app.Windows.Count = 16                    ← 看起来完全正常
wb.Name / wb.FullName / wb.Path / wb.Saved / wb.Sheets
   → AttributeError('Item.Name') 等全部失败
```

同一脚本几十分钟前还能正常读，中间没重启 WPS、没改代码。

**根因**：win32com 的类型库缓存（`gen_py`）损坏或缺失后，`GetActiveObject` 退回 **dynamic dispatch**；WPS 的 Workbook 对象没有可供 getattr 解析的类型信息，于是每个具体属性都抛 `AttributeError`。**集合级属性（`Count`）走另一条路径，所以还能用**——这个假象最容易让人以为对象是好的，然后误判成「WPS 卡死 / 弹了模态框 / 挂错进程」。另：`app.Name` 返回 `'Microsoft Excel'`、`Version` 返回 `'12.0'` 是 WPS 的兼容伪装，**不能据此判断挂错了进程**（判真实身份看 `app.Path`，见坑 1）。

**正确写法**：`W.attach()` 已内置自愈——探针读的是 `Workbooks.Item(1).Name`（不是读 Count），失败就打印提示、改用 `gencache.EnsureDispatch` 重建缓存重挂一次，再失败才抛错。手写脚本照抄这段：

```python
import win32com.client as win32
try:
    win32.GetActiveObject("ket.Application").Workbooks.Item(1).Name
except Exception:
    import win32com.client.gencache as gencache
    app = gencache.EnsureDispatch("ket.Application")   # 重建类型库缓存
```

**验证**：重建后 `app.Workbooks.Count` 和 `app.Workbooks.Item(1).Name` 都通了再往下走；工作簿数变了说明可能挂到另一个实例，先核对清单（`attach()` 会打印这条告警）。

---

## 坑 66：单行多列 `Range.Value = tuple` 会抛 `DISP_E_EXCEPTION`

> 2026-11-13，同一张业务台账。

**现象**：

```python
sh.Range('E16:F16').Value = ((29, 0.3152),)   # com_error -2147352567 发生意外
sh.Range('E16:F16').Value = [[29, 0.3152]]    # 同样失败
sh.Range('T2:U52').Value = ...                # 51 行 × 2 列，一次成功
sh.Range('E16').Value = 29                    # 单格成功
```

**根因**：WPS 对 `Range.Value` 赋 tuple 的**形状推断不稳**——**单行多列最容易翻车，多行多列反而正常**。与是否合并、是否保护无关（实测 `ProtectContents=False`、`MergeCells=False`）。

**正确写法**：不要自己写 `Range.Value`，一律 `W.write()`。它带降级链 **整块 → 按行 → 按格**，降级时打印告警并返回 `'bulk'/'row'/'cell'`；降级有格数上限（默认 200 格），超上限直接抛错，**不许悄悄退化成逐格**（那会撞坑 5 / 坑 44 的超时）。

```python
mode = W.write(sh, "E16:F16", ((29, 0.3152),))
if mode != "bulk":
    print("走了降级：", mode, W.read(sh, "E16:F16"))   # 降级必须回读核对
```

**验证**：返回值非 `'bulk'` 就立刻 `W.read()` 回读那一片；日志出现「降级写入 N 格」必须在汇报里说明。

---

## 坑 67：展示前不查隐藏行列，选中给用户看等于什么都没看到

> 2026-11-13，某个汇总 sheet 的 AD..AM 十列全部 `Hidden=True`、`ColumnWidth=0`。

**现象**：`W.read` 正常读回这些列的值，据此报出汇总数据，再 `app.Union(sh.Range('AD11:AM11'), sh.Range('A71:AA74')).Select()` 选中给用户看——**用户屏幕上什么也看不到**，反馈「你选中的隐藏的列，我看不到」。

**根因**：COM 读值**不分显示状态**，隐藏列的值照样读得到；`Select` 也不管可见性。于是「数据是对的 + 选中的是隐藏列」= 用户完全无法验证你的结论。

**正确写法**：展示前先 `W.hidden_axes(sh, addr)` 查；要用户看见就临时取消隐藏，**但绝不能保存**（否则把用户的显示设置永久改掉）：

```python
cols, rows = W.hidden_axes(sh, "AD11:AM11")      # (['AD',...,'AM'], [])
W.show(app, wb, sh, "AD11:AM11", unhide=True)    # 取消隐藏 + 列宽 8.43 + 打印告警
# show() 返回 (sheet名, 选区地址, 告警文本)；告警非空必须写进给用户的回复
# ⚠️ 取消隐藏之后不许 wb.Save()，除非用户明确要求
```

**验证**：`show()` 返回的第三项为空，才算「用户一定能看见」；非空就把它原话告诉用户。

---

## 坑 68 · State 默认把 Calculation 拨回自动，照模板写大批量反而全程重算

**现象**：照 SKILL.md 标准流程写了 `with W.State(app):`，几万格批量写入比不加 State 还慢，风扇狂转，WPS 长时间无响应；有人说「我明明开了手动计算，怎么还慢」。

**根因**：`State` 的 `SET_ON_ENTER` 里有 `Calculation = -4105`（`xlCalculationAutomatic`），本意是把「上次脚本可能留下的手动计算」拨回自动，避免交付后用户看到一屏旧值。但大批量写入时，自动计算意味着**每写一批就整簿重算一次**，与坑 17「大批量切手动计算」正好相反。v18 及之前没有参数可绕，只能二选一：要么不用 State 手写开关（违反铁律 6），要么忍着慢。

**正确写法**（v19 起）：

```python
app = W.attach()
with W.State(app, manual_calc=True):   # 进入切 -4135（手动），退出按 WPS 默认状态还原（坑 83）
    wb = W.book(app, "台账")
    sh = W.sheet(wb, "明细")
    W.write(sh, "A2:J20001", rows)
    W.write_formula(sh, "K2:K20001", fs)
    app.CalculateFull()                # ← 手动计算期间保存前必须全量重算（坑 60）
    wb.Save()
W.assert_clean(app)
```

- `manual_calc=True` 只改进入时的那一步，退出仍按 WPS 默认状态还原为自动，不会把用户的自动计算关掉（坑 83）。
- `screen_off=True` 同理（进入关 `ScreenUpdating`），超大批量可与 `manual_calc` 同时开。
- **默认参数行为与 v18 完全一致**，既有脚本一行不改。
- 只改几十个单元格不要开，自动计算更快也更安全。

**如何验证**：脚本里打印 `app.Calculation`，进入前应是 `-4105`、块内 `-4135`、退出后回到 `-4105`（若用户原本就是手动，退出应回到 `-4135`）。2026-11-17 在 et.exe（14 个工作簿）真机实测：`-4105 → -4135 → -4105`，`DisplayAlerts` 同步还原，`W.check(app)` `ok=True`。

## 坑 73：用户说「我选中的位置」，先读 `Selection` 再动手

**现象**：用户说「选中的位置」「这里」「这块」，脚本按自己算的行列区间写，结果漏了用户实际选中的两行（2026-11-27 现场：用户已选中 `R66:AA91`，脚本只处理了其中一部分）。

**根因**：没读 `Selection`，凭「上一条需求里的行号」推断；而 WPS 的 `Selection` 与 Excel 有差异，写错属性还会抛异常把人劝退。

**正确写法（`W.selection(app)`）**：

```python
d = W.selection(app)      # {workbook, sheet, address, row, col, rows, cols, count, text}
# 先回显给用户：「明细表」R66:AA91，26 行 10 列 —— 是这个块吗？
```

要点：

- **WPS 表格的 `app.Selection` 直接就是 `Range`**，`rng.Address` 是属性（坑 52）。
- **`Selection.Type` 在 WPS 里不存在**，读会抛异常。不要写 `if app.Selection.Type == 2:`（那是 Excel 的写法）。
- 选区不含 sheet/簿信息，必须另读 `app.ActiveSheet.Name`、`app.ActiveWorkbook.Name`。
- 无选区时返回活动单元格（1 行 1 列），不是报错。
- 多选区（Ctrl 点选）`Address` 形如 `$A$1:$C$3,$E$5`，`Rows.Count` 只反映第一块，必须按 `Areas` 分段处理。
- 脚本自己算出的区间与用户选区冲突时，**以用户选区为准**，并把两者差异说出来。

**如何验证**：读到的 `address`/`rows`/`cols` 必须出现在给用户的回复里，用户点头再往下走。2026-11-27 真机只读实测：返回 `{'address': '$A$1:$J$6', 'rows': 6, 'cols': 10, ...}`，`check()` `ok=True`。

## 坑 74：整块贴格式后，多出来的行要「清格式 + 对齐行高」

**现象**：复制上一块 5 行（块头 + 4 条数据）的格式到本期位置，本期只有 2 条差异，剩下 2 行留下「A 列加粗 + 全边框」的空框，用户一眼就看出是模板没擦干净。

**根因**：`PasteSpecial(-4122)`（xlPasteFormats）是按源区域行数整块贴的，不会因为目标数据少就自动缩；而且 `ClearFormats()` **清不掉行高**，只清格式还会留下被撑高的行。

**正确写法（`W.trim_extra_rows`）**：

```python
# 已贴了 M 行格式，实际只有 N 行数据，多出 n_extra = M - N 行
W.trim_extra_rows(sh, first_extra_row=base + N, n_extra=M - N,
                  col_from="A", col_to="P")
# 内部等价于：
#   sh.Range("A101:P102").ClearFormats()
#   sh.Rows("101:102").RowHeight = sh.Rows(103).RowHeight   # 参照多余区「下一行」，不硬写 13.5
```

- 行高参照取**多余区下一行**的 `RowHeight`，不同表默认行高不同，硬写 `13.5` 会明显对不齐。
- `ClearContents()` 只清内容不清格式，`ClearFormats()` 只清格式不清行高 —— 两个都不是「擦干净」。
- 一次 `Range` + 一次 `Rows` 调用就够，别逐行循环（坑 5）。

**如何验证**：改完把这块选中截图/导 PNG 看，多余区应无边框、无加粗、行高与相邻行一致。

## 坑 75：WPS 只把**第一个**表格实例注册进 COM，第二个永远挂不上

**现象**：WPS 开了两个表格窗口（任务管理器里两个 `et.exe`），`attach()` 只能挂到第一个，第二个工作簿在 `Workbooks` 里根本看不到；反复重试、重启脚本都没用。

**根因（2026-11-27 实测结论）**：WPS 只在第一个实例启动时把 ProgID 注册进运行对象表（ROT），后续实例不注册；同时阉割了 `OBJID_NATIVEOM` 兜底通道（`SendMessageTimeout(hwnd, 0x3D=WM_GETOBJECT, 0, -16=OBJID_NATIVEOM)` 两个窗口都返回 `lresult=0`）。**机制层面无解，不是脚本写法问题，别反复试。**

顺带实测：本机正式版 `12.1.0.29670` 上 **`et.Application` 直接报「无效的类字符串」**，只有 `ket.Application` / `Excel.Application` / `KET.Application` 能通，且都指向同一实例。所以别按「正式版 et / 抢先版 ket」分 ProgID。

**正确写法**：`attach()` 已是尝试链，`progid=None` 时按顺序试：

```python
TABLE_PROGIDS = ("ket.Application", "Excel.Application", "KET.Application", "et.Application")
app = W.attach()        # 第一个挂上的胜出；全失败才抛 RuntimeError 并带上最后一次错误
```

**挂不上时的决策树**（照这个走，不要自己发明）：

| 情况 | 做法 |
|---|---|
| 能挂上，但目标簿不在 `Workbooks` 里 | 目标簿在第二个实例 → 走下面「挂不上」 |
| 只需**读**数据 | `openpyxl` 直读磁盘文件（只读，不改） |
| 需要**写**且必须保格式 | 请用户关掉第一个实例、或把目标文件单独另存/另开一个 WPS；不自己 Quit |
| 文件是 Foxmail 附件 | 只读副本在 `%APPDATA%\Foxmail7\Temp-<PID>-<时间戳>\Attach\<文件名>.xlsx`，全盘扫描跳过 AppData 会漏 |
| 要先找到文件 | 用 `python find.py -n 20 关键词`（Everything 命令行），不在这册讲，见 Agent 的 TOOLS 记忆 |

**⛔ 绝不为了「腾出 COM 注册位」去 `Quit()` 第一个实例** —— 那是用户正在编辑的工作，可能带未保存修改。这条已写进 SKILL.md 红线。

**如何验证**：`tasklist | findstr et.exe` 看实例数；能挂上时 `W.component(app) == 'excel'` 且 `Workbooks.Count` 与你肉眼数的一致。

## 坑 76：`Range.Value` 赋值会吃掉**真实存在的**文本前缀 `'`

**现象**：源表 J 列编码的值是 `'1234567890123456789`（示例串，非真实号码）（19 字符，那个 `'` 是**真字符**，不是显示用的前缀），`Value` / `Value2` / `Formula` / `Text` 读出来都是 19 字符。用 `W.write` 写进目标表后，读回来只剩 18 字符，`'` 不见了。

**根因**：写值时 WPS 把首字符 `'` 当「文本前缀」语法处理，不写进单元格，于是 `'1234567890123456789` 变成文本 `1234567890123456789`。唯一能保留的公式常量写法 `="'1234567890123456789"` 会把整列变公式，不可接受。

**正确写法**：整块搬运一律走 `Copy + PasteSpecial(-4163)`，不走 Python 中转：

```python
W.copy_paste_values(src_sh, "J2:J45897", dst_sh, "J2")   # 逐字保留，19 字符原样
```

- 已经用 `W.write` 写的列，唯一补救是重新从源表 `copy_paste_values` 覆盖，不要试图在 Python 里拼 `'`。
- 判断要不要走这条路：源值里出现 `'` 开头、或「读回长度比预期少 1」，就是它。

**如何验证**：写完回读 `len(str(v))`，与源表逐格比对差异数必须为 0（2026-11-27 实测 93 列 0 差异）。

**适用范围（v25）**：这个缺陷只存在于 `write` / `write_text` 路径。`copy_paste_values` 走剪贴板，`'` 原样保留，**是这类列的正确做法**。

## 坑 77：General 格式下写 18 位纯数字字符串 → 科学计数法，精度**不可逆**丢失

**适用范围（v25 收窄）**：本条只适用于「无法整块搬运、必须逐值写入」的场景。整块搬运一律走 `copy_paste_values`（走剪贴板，不经值解析，不存在这个问题）。

**现象**：编码 18 位纯数字（无 `'`）用 `W.write` 写进 General 格式的列，45897 行全部变成 `3.02019051306065e+17`，再读回来已经不是原值。

**根因**：字符串内容全是数字时，WPS 按「数字」解释写入，18 位超过 double 的 15~16 位有效精度，尾数被截断。写进去就丢了，改格式也救不回来（只能从源表重贴）。

**正确写法（`W.write_text`）**：先 `NumberFormat='@'`，写完再还原原格式：

```python
W.write_text(sh, "J2:J45897", rows)   # 内部：'@' → 写值 → 还原原 NumberFormat
```

- 顺序不能反：**先 General 再写**必转数字；**先 `@` 写入再改回 General** 值仍是文本，安全。
- 列本来就要保留为文本的，直接留 `@`，不用还原。
- 整块搬运（源表已有正确值）优先 `copy_paste_values`，比 `write_text` 更快也更不会出错。

**⛔ 禁止的反向操作**：不要因为回读看到 `e+17` 就主动设 `'@'` 重写。
先确认是不是真的丢精度：用 `.Value` 读回看字符串长度，不要看 `.Text` / 屏幕显示
（列宽不足也会显示 `e+17`，见坑 79）。源值原有格式一律不动。

**如何验证**：写完回读首/中/尾三格，`len()` 与源一致、无 `e+` 字样。

## 坑 78：`Copy` 之后不 `Activate` 目标表，会贴**残留剪贴板**且零报错

**现象**：`copy_values(ss, 'A2:CO45897', 'A2', sm)` 对 427 万格，3.6 秒就返回「成功」，但对比块 `BF:BI` 差异数纹丝不动、`A:BE` 反而多了 39 行差异、行序整体错位。没有任何异常。

**根因**：`Range.Copy()` 之后没有激活源表/目标表，WPS 在**非活动表**上执行 `PasteSpecial` 时贴的是剪贴板里上一次的残留内容（或贴到活动表的同名区域），既贴错位置又不报错。**「快得不正常 + 差异数为零」就是它。**

**正确写法（`W.copy_paste_values`，顺序不能少任何一步）**：

```python
src_wb.Activate(); src_sh.Activate(); src_rng.Select(); src_rng.Copy()
dst_wb.Activate(); dst_sh.Activate(); dst_rng.Select(); dst_rng.PasteSpecial(-4163)
app.CutCopyMode = False        # 收尾清虚线框（坑 40）
# 校验：目标首格非空；差异数应随数据变化
```

- 2026-11-27 实测：427 万格正确顺序耗时 22 秒（Copy 0.5 + PasteSpecial 14 + `CalculateFull` 21.7，手动计算下重叠），贴完 93 列 0 差异。
- **`copy_values` 已废弃**：它没有 Activate，内部已转调 `copy_paste_values` 并打印废弃提示，旧脚本行为被就地修好。
- `verify=True` 会在首格为空时抛 `RuntimeError`；大区域建议保留校验，别为省一次调用关掉。

**如何验证**：贴完必须做「差异数」比对（`W.diff`），不能只看函数有没有报错。差异数应与本期新增行数同量级变化，不动就是贴错了。

## 坑 79：取消隐藏时顺手 `ColumnWidth = 8.43`，模板列宽会被**全部冲掉**

**现象**：`show(..., unhide=True)` 之后，模板精心调好的 A~J 十列**全部**变成同一个宽度（实测都成了 9.0583），G 列 11 位手机号显示成 `1.88E+10` 甚至 `####`。用户第一句话是"列宽全乱了"。

**根因**：`rng.EntireColumn.ColumnWidth = 8.43` 是**无差别覆盖**——它不判断哪列隐藏、哪列本来多宽，一律重设成默认字符宽。而隐藏列**从来没有丢宽度**：`.xlsx` 里隐藏列仍是 `<col hidden="1" width="...">`，`Hidden = False` 一拨，原宽自然回来，根本不需要重设。

**正确写法**：

```python
# 取消隐藏：只动 Hidden
rng.EntireColumn.Hidden = False
# 只有宽度确实为 0 的列才兜底（正常文件几乎不会发生）
W.fix_zero_col_width(rng)          # 逐列判 if ColumnWidth == 0 才补，其余列一字不动
```

**附带发现（很值钱）**：COM 的 `ColumnWidth` 与保存后 `.xlsx` 里 `<col width>` 的值**恒定差 0.625**（WPS 的字符宽含 padding）。所以想得到 XML `width=10.875`，COM 要设 `10.25`。要对齐模板数值就用 `W.set_col_width(sh, "G", 12.5)`，它替你扣掉这 0.625，末尾还能带 `hidden=True` 设回隐藏。

**如何验证**：取消隐藏**前后各回读一次每列 `ColumnWidth`**，逐列比对必须完全一致；只核「隐藏没了」是不够的。

## 坑 80：删主表行后，其他 sheet 引用主表的公式会**集体失真**

**现象**：在主表（明细）删掉若干行后，其他 sheet 上引用主表区域的 `LET` / `XLOOKUP` / `COUNTIFS` 结果整片变 0、错位或只剩部分；但脚本回读公式文本**全对**、错误值扫描也**没有 `#`**。人眼看公式没错，数字全错。

**根因**：跨 sheet 引用写的是**区域**（如 `明细!B2:B3000`），删行/插行后 WPS 会把引用区域**跟着缩小**，而 `LET` 里的中间变量区域重算在 WPS 上并不可靠——一删行整条计算链就漂了。这属于「回读值证明不了结果正确」的同一类问题（参见坑 64 / 67）。

**正确写法：不要在活副本上指望公式自己重算，从母版固化值。**

```python
with W.State(app, manual_calc=True):
    master.Activate(); app.CalculateFull()          # 母版全量重算（坑 60）
    W.copy_paste_values(master_sh, "B2:M3000", tgt_sh, "B2")   # 整块 Copy + PasteSpecial(-4163)
    app.CutCopyMode = False
    d = W.diff(W.read(tgt_sh, "B2:M3000"), W.read(master_sh, "B2:M3000"))
    assert d == [], "固化后与母版差异 %d 格" % len(d)   # diff 返回 list，判空不是判 0
```

**如何验证**：①`W.diff` 差异必须 **0**；②抽 3 个原公式格，确认现在是常量而不是公式（`Range.Formula` 不再以 `=` 开头）；③`CalculateFull` 之后再读一遍，数值不再变化才算稳。

## 坑 81：删行/筛选后 `End(xlUp)` 会**漏读**，三种行数口径都不可靠

**现象**：明明有 1804 行数据，`sh.Cells(sh.Rows.Count, 2).End(xlUp).Row` 报 **1701**。按这个行数去循环，最后 103 行整段漏处理，而且不报错。

**根因**：`End(xlUp)` 三个坑叠在一起——①末行之下有清零残留/空行；②**筛选态**下它按「可见区域」跳；③删行后 `UsedRange` 与 `End` 的内部缓存没刷新（见坑 16 UsedRange 黏旧值）。

**正确写法**：行数一律走 `WorksheetFunction`，别用键盘宏思维。

```python
n = int(app.WorksheetFunction.CountA(sh.Range("B2:B" + str(sh.Rows.Count))))
# 条件计数注意：CountIf(range, "<>某值") 会把**空单元格也算进去**（Excel/WPS 同语义）
n_not = int(app.WorksheetFunction.CountIfs(rng, "<>华东", rng, "<>"))
# 或等价写法：CountA(rng) - CountIf(rng, "华东")
```

**如何验证**：三种口径各算一遍对账——`CountA`、筛选后 `Subtotal(103, ...)` 可见计数、Python 侧逐块读回后自己 `len()`。三者不一致说明区域内还有空行/筛选残留，先查清再动。

## 坑 82：`win32com` 返回值已经是 Python `str`，写 `.Split()` / `.Trim()` 会 `AttributeError`，且**整批静默失败**

**现象**：`addr = sh.Range("A1").Address`（返回 `'$A$1:$J$20'`），接着 `parts = addr.Split(":")` → `AttributeError: 'str' object has no attribute 'Split'`。更坑的是这句在 `for ... : try: ... except Exception: pass` 里，异常被吞，循环里**一个都没处理**，脚本正常退出，用户以为改完了。

**根因**：`.Split` / `.Trim` / `.Substring` / `.ToUpper` 是 .NET / VBA 的字符串方法名；`win32com` 已经把 COM 的 `BSTR` 转成 Python `str`，Python 的 `str` 上只有小写方法。两套名字混用是写 VBA 迁移脚本时的高频事故。

**正确写法**：全小写；没有直接对应的方法就换写法。

| 错 | 对 |
|---|---|
| `s.Split(":")` | `s.split(":")` |
| `s.Trim()` | `s.strip()` |
| `s.Substring(1, 3)` | `s[1:4]`（Python 切片是左闭右开） |
| `s.ToUpper()` / `s.ToLower()` | `s.upper()` / `s.lower()` |
| `s.StartsWith("A")` / `s.EndsWith("1")` | `s.startswith("A")` / `s.endswith("1")` |
| `s.PadLeft(6, "0")` | `s.zfill(6)` 或 `s.rjust(6, "0")` |

`scripts/lint_com.py` 的 **R8** 已覆盖这张表（`.Replace(` 除外——`Range.Replace(...)` 是真实 WPS API）。

**如何验证**：`python scripts/lint_com.py 你的脚本.py` 的 R8 零命中；另外**批量循环里禁止裸 `except: pass`**，至少要计数并打印失败条数，否则「静默全失败」永远发现不了。

## 坑 83 `State` 收尾还原「用户原值」，结果被 `check()` 判成脏

**现象**：用户自己把计算模式设成手动（或开工时正复制着一块、或关过警告），脚本跑完 `W.assert_clean(app)` 抛
`WPS 状态未还原: Calculation -4135`。回读一看，状态一字不差——正是用户开工时的值。

**根因**：两个假设打架。`check()` 拿「WPS 默认值」当唯一判据（`-4105` / `True` / `0`），
而 `State.__exit__` 忠实还原 `bak`。于是**还原得越忠实，越容易被判脏**。

**为什么危险**：铁律 6 要求体检不过不许报完成 → 一个完全正确的脚本卡在收尾；
更糟的是，为了消警会有人手写 `app.Calculation = -4105` —— **那才真的把用户的手动计算改掉了**。
同一类误报不止 `Calculation`：`CutCopyMode=1`（开工时刚 Copy 没粘贴）、`DisplayAlerts=False`、
`ScreenUpdating=False`、`Interactive=False`，五个开关全中。

**正确写法（v23 起，2026-11-30 定）**：收尾一律还原「WPS 默认状态」，`bak` 只用来决定要不要告警。

| 开关 | 收尾还原到 |
|---|---|
| `Calculation` | `-4105`（自动） |
| `ScreenUpdating` / `Interactive` | `True` |
| `CutCopyMode` | `0` |
| `DisplayAlerts` | 表格 `True`、文字 `-2`、演示 `2`（`default_alerts()`） |

依据：用户几乎不会主动开手动计算、主动关警告；「默认状态」才是要交还的状态。
开工值 ≠ 默认值时打印一行告警，照实写进汇报：
`[wps_bulk] 开工时这些开关不是 WPS 默认值，收尾已按默认恢复：Calculation -4135→-4105…`

**代价**：开工本是手动计算的大簿子，切回自动会触发一次全量重算，会顿一下——
所以 `Save()` 与 `CalculateFull()` 都要在切回之前做完。

**如何验证**：假对象造三种开局（表格 `-4135`+关警告+`CutCopyMode=1`、文字 `-2`、演示 `2`），
退出后 `W.check(app)["ok"] is True`；默认开局不打印告警，只有手改过才告警。

## 坑 84：源值格式零干预 —— 别为了「看起来干净」改写源单元格格式

**现象**：源表里有一类单元格，值是 `'` 开头的真实文本（`'` 是字符本体，不是显示用的文本前缀标记），
或长度超过 15 位的数字串。General 格式下它们显示成 `3.02E+17`、长度看着不对、四种写法都复现不出原值。
于是极易触发同一个动作——设 `NumberFormat='@'` 重写一遍，让它「显示正常」。

**为什么必须停手**：

1. 目标不是「把值改正常」，是「把源值原样搬到目标表」。源表的值是对的，改它就是引入新错误。
2. 这类值多是必须逐字保真的编码。一旦改写格式或重写内容，现场看不出差别，事后极难追溯。
3. 整块搬运走 `copy_paste_values`（剪贴板）本身就保真，不存在「需要修」的问题。

**正确做法**：

| 场景 | 做法 |
|---|---|
| 源表已有正确值，搬到目标表 | `W.copy_paste_values(...)`，一列不判、一格不改 |
| 目标区域原有格式 | 不动 `NumberFormat`，原来是什么就是什么 |
| 想确认有没有丢精度 | `.Value` 读回，看 `len(str(v))`；**不看 `.Text`，不看屏幕** |
| 确实必须逐值写（极少数） | 才考虑 `write_text` + `NumberFormat='@'`，并在回复里说明为什么无法整块搬 |

**反例（一次换期的事故链）**：

1. 先设整列 `@` 再分 10 批写入 —— 多余动作
2. 后来把整列改回 General —— 45897 行当场全变 `3.02e+17`
3. 从源文件整列读回重写才恢复 —— 白折腾一轮

**一句话**：看到 `e+17`，先确认是不是显示问题（列宽，坑 79），再确认是不是 `.Value` 真的短了；
两者都不是，什么都不要做。

## 建表经验

1. **块复制是最高效的建表方式**：做好第一块后 `Copy + PasteSpecial(-4104)` 到目标位置，格式、合并单元格、行高、数字格式、公式结构全部继承，只需改「数值 + 表头文字 + 绝对引用区域」三类（绝对引用见坑 33）。
2. **`PasteSpecial(Paste=-4104)` = xlPasteAll**，保留公式/格式/边框；`-4163` 只贴值会丢公式，建表不要用。
3. **`Worksheet.Sort` 对象排序**（坑 8 延伸）：`SortFields.Add(...)` + `SetRange` + `Header=2` + `Apply()` 在 WPS 稳定可用，位置参数比命名参数可靠。
4. **改表头文字用字符串替换**（如 `'上月' → '本月'`），比逐字敲更容易保持一致；但前提是先读到完整原值，避免截断。
5. **写完数据必须 `app.Calculate()` 再读**，否则 RANK / COUNTIFS 这类依赖其他区域的公式读到的是旧值。
6. **动用户正在编辑的文件前先备份**：`shutil.copy2` 一份 `xxx_备份YYYYMMDD.xlsx`，并告诉用户备份路径。
