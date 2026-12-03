---
name: wps-live-edit
version: v26
description: 通过 win32com 挂载用户已打开的 WPS 文字/表格/演示实例读写内容（.docx/.doc、.xlsx/.xls、.pptx/.ppt）。用于文件被 WPS 独占锁定、不能关也不能另开副本、只改局部内容且必须保住其余格式的场景。两种模式：显性（Activate 并选中目标区域，用户看得见操作）/勿扰（后台静默不抢焦点），执行前必须先确认，没指定就先问。核心：挂载不新建、绝不 Quit、只动目标文档、写入回读再 Save。**硬约束：表格读写一律整块 Range，禁逐格 Cells 循环；源表已有正确值时整块搬运用 copy_paste_values，不要 write 中转，否则会吃掉文本前缀 '、把 18 位数字转科学计数法；源值已有正确值时一律不设 NumberFormat、不转文本、不重写（坑 84）；取值前先 bounded()；app 级开关一律 with State(app) 包住全部业务（大批量写入加 manual_calc=True，保存前 CalculateFull），收尾还原 WPS 默认状态，禁手写备份还原；文档已有内容默认局部改，禁 Content.Delete() 整篇重写（必须重写先 backup_copy）；用户说「我选中的位置」先读 selection() 回显；排版问题先 export_pdf_png 导 PNG 攒一批改；PPT 绝不碰 TextRange.ParagraphFormat，段落分隔只用回车符CR，改完必 Export 导 PNG 核验；脚本运行前必跑 scripts/lint_com.py 自检（R1~R8，R6/R7/R8 硬失败）。写代码前先读 SKILL.md 顶部红线。** 内含 84 条分册坑库（pits-word/sheet/ppt）、API 速查、工程实践，以及表模块 scripts/wps_bulk.py（读写全走它：State/写入降级/数据条实心/隐藏行列/选区读取/整块搬运/文本安全写入/格式尾插裁剪/列宽换算）。给用户展示前先查隐藏行列（坑 67）。挂不上先数 et.exe：WPS 只注册第一个表格实例，et.Application 在正式版已失效（坑 75）。
---

# WPS 在用手改文档（挂载式后台编辑）

> 版本 v26（2026-12-04）｜版本号两处：本行 + frontmatter `version`，改版本时两处一起改

> ## 开工卡（四行，任何脚本开工前先照抄）
>
> 1. `import wps_bulk as W`；`app = W.attach()`（多 ProgID 尝试链，坑 75）
> 2. 全部业务写在 `with W.State(app):` 里，**禁止手写 app 开关的备份还原**（大批量写入用 `W.State(app, manual_calc=True)` 切手动计算，保存前自己 `app.CalculateFull()`，坑 68）
> 3. 结尾 `W.assert_clean(app)`，并清点 `wb.Saved`，两项不过不许报完成
> 4. 运行前先过 lint，**PowerShell 5.1 不支持 `&&`**，用分号 + 退出码判断串起来：
>
> ```powershell
> python scripts\lint_com.py 你的脚本.py; if ($LASTEXITCODE -eq 0) { python 你的脚本.py }
> ```
>
> 出现 `app.DisplayAlerts =`、`bak = app.DisplayAlerts`、`setattr(app, ...)` = 违规，lint 的 R6 直接判失败。**在 `with State(...)` 块里手写也算违规**——State 已经负责还原，块内再写一遍纯属白干。

> ## ⛔ 红线（动手写代码前先读这 11 条，命中即返工，不许"先跑跑看"）
>
> 1. **表格读写一律整块，禁止逐格** —— 禁止 `for r in ...: sh.Cells(r,c).Value = ...`，禁止循环里读 `.Text` / `.Formula`，禁止逐行 `.Rows(i).Delete()`。一律 `import wps_bulk as W`（技能自带 `scripts/wps_bulk.py`），用 `W.read` / `W.write` / `W.write_formula`。**逐格 20 万格要 3~5 分钟，整块不到 1 秒**（坑 5 / 11 / 26 / 44）。
>
>    **源表已有正确值、整块搬到目标表时，用 `W.copy_paste_values`，不要 `W.write` 中转**：`'` 开头的真实文本前缀会被吃掉、18 位纯数字会转科学计数法丢精度（坑 76 / 77）。
> 2. **取值前先 `W.bounded(sh)`** —— `UsedRange` 可能是整列（`$A:$AF` = 3355 万格），直接 `.Value` 单次调用就能卡 20 秒以上（坑 62）。
> 3. **写完脚本、运行前先跑 `python scripts/lint_com.py 你的脚本.py`** —— 命中 R1~R8 一律先改再跑。**R6（裸写 app 开关）和 R7（保存无体检）是硬失败**；确需逐格（<20 格）在该行末尾写 `# noqa:cells` 并说明格数。
> 4. **挂载不新建** —— `GetActiveObject`，绝不 `Dispatch`。
> 5. **绝不 `Quit()`** —— WPS 单实例多文档，`Quit()` 会关掉用户全部已打开文档。**包括「为了腾出 COM 注册位」也不许 Quit**：多实例挂不上是无解的机制问题（坑 75），只能请用户关，不能自己动手。
> 6. **模式先确认** —— 显性 / 勿扰，用户没有明确指定就先问。
> 7. **app 开关一律 `with W.State(app):`，禁止手写** —— 出现 `app.DisplayAlerts = False`、`bak = app.DisplayAlerts`、`setattr(app, ...)` 就是违规（坑 63）。手写版中途抛异常，还原那行永远执行不到：2026-11-10 就这么把 `DisplayAlerts` 留在 `False` 两小时，用户关表格不再提示保存。
> 8. **PPT 绝不碰 `TextRange.ParagraphFormat`** —— 零报错摧毁整页渲染（坑 45）。
> 9. **给用户展示前先查隐藏行列** —— 隐藏列的值照样读得到，`Select` 也不管可见性，选中隐藏列用户**什么也看不到**；用 `W.show(..., unhide=True)`，取消隐藏后不许 `Save()`（坑 67）。**取消隐藏只动 `Hidden`、绝不许顺手设 `ColumnWidth`**——那是无差别覆盖，模板列宽会全丢、11 位手机号还会显示成 `1.88E+10`（坑 79）。
>
> 10. **文档已有内容时禁止整篇重写** —— 禁止 `doc.Content.Delete()` 清空重写；默认局部改（字符定位 / 段落格式 / 单元格 Range / 页眉页脚）。确需重写先 `W.backup_copy(doc)` 并在回复里说明「你手改的内容会被覆盖」（坑 69）。
>
> 11. **源值格式零干预** —— 源单元格已有正确值时只做整块搬运（`copy_paste_values`）：**不判断是不是数字、不设 `NumberFormat`、不转文本、不重写、不「修复成文本格式」**。源值显示成 `3.02E+17` 也不要动。
>
>     **判断是否真丢精度只能用 `.Value` 回读看字符串长度，不能看 `.Text` 或屏幕显示**（列宽不足时 11 位手机号都会显示成 `1.88E+10`，见坑 79，那是显示不是存储）。
>
>     `copy_paste_values` 走剪贴板，`'` 前缀和文本属性原样保留；`W.write` / `W.write_text` 走值解析，会吃掉前缀、会按数字解释 —— **这类列不许走 write 路径**（坑 84）。
>
> 第 1、2、3 条是历史上返工最多的三处。**references/ 是排错时才按需读的细节库，但上面三条现在就必须遵守**——不要因为"没读 references"就写出逐格脚本。

> ⚠️ **本技能有两种操作模式：显性操作 / 勿扰操作。执行前必须先确认用哪种；用户没有明确指定时，先询问，不要自行默认。** 详见下方「操作模式」。

## 什么时候用它

**该用：**
- 目标文档已经在 WPS 里开着，你不能关它，也不该另存一份副本
- 只改局部内容（几个字、几段话、几个单元格、几页幻灯片里的几个文本框），其余内容和格式必须原样保留
- 文件被 WPS 独占锁定，直接读写文件（python-docx、zipfile、openpyxl、python-pptx）会失败或被顶回
- **勿扰模式**：用户正在用电脑忙别的，你的操作**不能**把 WPS 顶到前台、不能抢焦点、不能弹窗
- **显性模式**：用户要盯着看你的操作过程，需要像人一样把目标表/sheet/单元格/形状选中、把进度显示出来

**不该用：**
- 无人值守的批量处理 —— 那种场景应该自己开实例（`Dispatch`），做完再 `Quit`，与本技能路线相反
- 目标文档根本没打开 —— 直接改文件更简单可靠

## 操作模式：显性 / 勿扰（执行前必须先确认）

本技能有**两种操作模式**，动作方式相反。**开始前必须确认用户要哪一种；用户没有明确指定时，先询问，不要自行默认。**

| | 勿扰模式（原行为） | 显性模式（新增） |
|---|---|---|
| 焦点 | 不抢焦点，后台静默 | **抢焦点**，把目标窗口顶到前台 |
| 窗口 | 不动 `Visible` / `WindowState` | `app.Visible = True`，必要时置前/最大化 |
| 激活 | 不 `Activate` | `wb.Activate()` / `doc.Activate()` / `sh.Activate()` |
| 选中 | 不碰 `Selection` | 操作前 `Range.Select()` 选中将改的区域 |
| 用途 | 用户在用电脑、怕被打断 | **调试 / 演示，用户要看得见操作进度** |
| 演示效果 | 只见结果 | 像人一样一步步"点"到目标表/sheet/单元格 |

**两种模式共用的铁律不变**：挂载不新建、**绝不 `Quit()`**、只动目标文档、写完回读再 `Save()`、用完恢复 `DisplayAlerts`。

### 显性模式怎么写：让操作"被看见"

像人一样：**先激活目标工作簿 → 激活目标工作表 → 选中将操作的单元格/区域 → 再写入**，每一步用户都能在屏幕上看到。

```python
app.Visible = True                 # 确保可见
wb.Activate()                      # 目标工作簿顶到前台
sh.Activate()                      # 激活要操作的工作表
sh.Range(sh.Cells(r1, c1), sh.Cells(r2, c2)).Select()   # 选中将改的区域，用户可见
# ……执行写入 / 写公式……
app.Calculate()
wb.Save()                          # 仍然只保存目标文档
# 绝不 app.Quit()
```

文字同理：`doc.Activate()` 后，把要改的 `Range` 选中（`rng.Select()`）再写入。

### 勿扰模式怎么写：后台静默（= 原来的写法）

不 `Activate`、不改 `Visible`、不碰 `Selection`，直接对目标对象读写：

```python
sh.Range(sh.Cells(3, 1), sh.Cells(3 + len(rows) - 1, len(rows[0]))).Value = rows
app.Calculate()
wb.Save()
```

**注意**：显性模式下 `Selection` 会被脚本改变，用户当前光标/选区会被移动——这是"要被看见"的预期代价，但要提前跟用户说清楚；无论哪种模式，都**不要 `Quit()`**、不要关用户其他文档。

## 六条铁律

1. **读写整块，不逐格**：表格一次 `Range(...).Value` 取回 tuple of tuples，在 Python 里处理完再一次性整块写回；禁止在 `for` 循环里碰 `Cells`、禁止逐行 `Rows(i).Delete()`、禁止逐格读 `.Text` / `.Formula`。写表格脚本一律 `import wps_bulk as W`（技能自带 `scripts/wps_bulk.py`），运行前跑 `scripts/lint_com.py`。**这是本技能最高频的返工点**（坑 5 / 11 / 26 / 44 / 62）。`W.write()` 自带降级链（整块 → 按行 → 按格），返回值不是 `'bulk'` 说明降级了，必须回读核对（坑 66）。
2. **挂载，不新建**：用 `win32com.client.GetActiveObject(...)` 挂到用户**已经在运行的** WPS 上。不要用 `Dispatch(...)`，那会另起一个进程、另开一份文件，还可能与用户正在编辑的副本冲突。挂上了但工作簿属性全读不出（`AttributeError('Item.Name')`）是 win32com 类型库缓存坏了，**不是 WPS 卡死**——`W.attach()` 已内置重建缓存重挂，手写时探针要读 `Workbooks.Item(1).Name` 而不是 `Count`（坑 65）。
3. **绝不 `Quit()`**：WPS 是单实例多文档，`Quit()` 会**关掉用户全部已打开文档**。只对目标文档调 `Save()`。
4. **按模式决定是否抢焦点**：**勿扰模式绝不碰** `Activate()` / `Visible` / `Selection`（前两个会把窗口顶到前台，`Selection` 会抢走用户的光标和选区）；**显性模式才用**这三个，并严格按"激活工作簿 → 激活 sheet → 选中目标区域"的顺序显式展示（见「操作模式」）。两种模式下读写本身都优先走对象直取：文字 `Document.Range(a, b).Text`，表格 `Range.Value`（整块，见铁律 1），演示 `Shape.TextFrame.TextRange.Text`（改完要重取 TextRange）。**唯一例外**：整行/整块删除走 `Selection.Delete` 时，必须先 `wb.Activate()` + `sh.Activate()` 再 `Select()`（否则报"发生意外"，见 [references/pits-sheet.md](references/pits-sheet.md) 坑 54）——这一步会短暂抢焦点，执行前先告知用户。
5. **只动目标文档**：不要对**别人的**文档 `SaveAs` / `Close()`，不要改 `ActiveDocument`。对目标文档另存为新文件是允许的，但必须先判空目标路径、传 `FileFormat=51`、前后比对源文件 `size+mtime`，并告知用户"模板窗口会消失、模板要重新打开"（坑 59）。
6. **善后（强制，禁止手写）**：任何脚本必须用 `with W.State(app):` 包住全部业务，**禁止手写 `bak = app.DisplayAlerts` 一类备份还原**——2026-11-10 事故就是这么来的（第 4 次同类）。脚本结尾必须 `W.assert_clean(app)` 通过，否则**不许向用户报完成**。另：动工作簿前先 `W.guard_saved(wb)` 读 `Saved`，为 `False` 说明用户有未保存改动，先问，不许直接 `Save()`。详见「强制规则 A/B/C」。大批量写入用 `with W.State(app, manual_calc=True)`，别为了「切手动计算」又去手写 `app.Calculation`（坑 68）。**收尾一律回到「WPS 默认状态」（自动计算、警告开、刷新开），不还原用户开工时的特殊设置**——用户几乎不会主动改这些开关，而按原值还原会让体检误判成脏（坑 83）；真遇到了，`State` 会打印一行差异告警，照实写进汇报即可。

## 挂载与 ProgID（速记）

| 组件 | 首选（实测可挂载） | 备选 | MS Office |
|---|---|---|---|
| 文字 | **`kwps.Application`** | `wps.Application` | `Word.Application` |
| 表格 | **`ket.Application`** | `Excel.Application` → `KET.Application` → `et.Application` | 同上（已指向 WPS） |
| 演示 | **`kwpp.Application`** | `wpp.Application` | `PowerPoint.Application` |

**2026-12 本机 WPS 12.0 实测**：`wps.Application` / `wpp.Application` / `et.Application` 全部报「无效的类字符串」，只有 `kwps` / `kwpp` / `ket` 能通。ProgID 以实测尝试链为准，不要按「正式版 / 抢先版」猜。

**别按「正式版 et / 抢先版 ket」分 ProgID**：2026-11-27 实测 WPS 正式版 `12.1.0.29670` 上 `et.Application` 直接报「无效的类字符串」，只有 `ket` 系能通。`W.attach()` 已内置尝试链 `TABLE_PROGIDS = ("ket.Application", "Excel.Application", "KET.Application", "et.Application")`，第一个挂上的胜出，全失败才抛错并带上最后一次错误——**不要自己写单个 ProgID 去试**。

**挂不上先数进程**：`tasklist | findstr et.exe` 出现两个 `et.exe`，说明用户开了第二个表格实例，而 WPS **只把第一个实例注册进 COM**，第二个永远挂不上（机制层面无解，坑 75）。此时不要反复重试、不要 Quit 第一个实例：只读用 `openpyxl` 直读磁盘，要写就请用户关掉第一个实例或把目标文件单独另开。

**最关键的一条：很多机器上，`Word.Application` 已经被 WPS 注册并指向同一个 WPS 实现。** `word.Name` 会骗你（返回 "Microsoft Word"），`word.Path` 指向 WPS 安装目录才是真相——完整鉴别方法、三组件 API 对照表和 Word/Excel vs PPT 差异速查表见 [references/api-matrix.md](references/api-matrix.md)。

## 强制规则：WPS 全局状态必须还原

> 违反后果：用户会觉得 WPS「不受控制」——关文件不再问是否保存、点单元格没反应、公式不重算、复制虚线一直挂着。这是**对用户工作习惯的破坏**，按最高优先级处理。

### 强制规则 A：脚本结束必须完整还原 WPS 状态

| 开关 | 被改坏后的表现 | 正确值 |
|---|---|---|
| `DisplayAlerts` | 关闭文件不再提示「是否保存」 | `True` |
| `ScreenUpdating` | 点单元格没反应、界面不重绘 | `True` |
| `Interactive` | 用户完全无法操作 | `True` |
| `Calculation` | 公式不自动重算，数据看着是旧的 | `-4105`（xlCalculationAutomatic） |
| `CutCopyMode` | 单元格一直虚线闪烁、复制状态残留 | `False` |

> **演示（PPT）只有 `DisplayAlerts` 一个开关**，且在 `app` 上（`app.DisplayAlerts = 0` 关、`1` 开）。`p.DisplayAlerts`、`p.ScreenUpdating`、`app.Calculation`、`app.CutCopyMode` 在 PPT 上都不存在，照抄表格的还原代码会一路抛异常（见 [references/pits-ppt.md](references/pits-ppt.md) 坑 46）。

**推荐写法（唯一允许的写法）：**

```python
import sys
sys.path.insert(0, r"<技能目录>\scripts")
import wps_bulk as W

app = W.attach()
with W.State(app):          # 进入：备份全部存在的开关 + 关弹窗；退出：按 WPS 默认状态还原
    ...                     # 全部业务写在这里
W.assert_clean(app)         # 体检不通过直接抛错，不许带着脏状态报完成
```

**为什么禁止手写**：手写的 `bak = app.X` / `app.X = False` / `finally` 一旦中途抛异常（`com_error -2147352567` 这类），还原那行就永远执行不到。`State` 用 `__exit__` 兜底，异常路径同样还原；PPT 上不存在的属性自动跳过（坑 46）。

**大批量写入要开手动计算**：`State` 默认把 `Calculation` 拨回自动（`-4105`），照标准模板写几万格会全程边写边重算，反而更慢。这时写 `with W.State(app, manual_calc=True):`（进入切 `-4135`，退出按 WPS 默认状态还原为自动，**不是还原开工原值**，坑 83），**并且保存前必须自己 `app.CalculateFull()`**——手动计算期间不 `CalculateFull`，存下去就是旧值（坑 60 / 坑 68）。只改几十个单元格别开，用默认参数最省事。

**收尾体检（不通过就修）：**

```python
d = W.check(app)      # {'DisplayAlerts': True, 'ScreenUpdating': True, ..., 'ok': True}
assert d["ok"], d     # 或者直接用 W.assert_clean(app)
```

### 强制规则 B：备份必须发生在修改之前（`State` 已经替你保证）

原理只有一句：**先拿到原值，再改；否则拿到的就是改后的值，永远还原不回去。**

```python
# 错：先改后备份，备份到的是改后的值
app.DisplayAlerts = False
bak = app.DisplayAlerts        # ← 拿到的是 False，不是原值

# 对：交给 State，它在 __enter__ 里先备份全部开关再改
with W.State(app):
    ...
```

判断口诀：**看到「`xxx = False` 在前、`bak = xxx` 在后」，就一定拿不到原值。** 但现在不必自己判断——lint 的 R6 会把这类手写直接判失败，改用 `State` 即可。

多脚本连续操作时，每个脚本都独立 `with W.State(app):`，不能指望上一个脚本恢复好了。

**v23 起：`bak` 只用来判断「要不要告警」，不再参与还原。** 收尾固定还原成 WPS 默认状态（`Calculation=-4105 / ScreenUpdating=True / Interactive=True / CutCopyMode=0`，`DisplayAlerts` 按组件取 `True / -2 / 2`），见坑 83。

### 强制规则 C：多脚本任务，每个脚本都要独立善后

- 每个脚本自带 `with W.State(app):`，异常路径也还原
- 任务最后单独跑一次「状态还原脚本」，把 5 个开关全部拨回默认
- 还原脚本**只读写开关，不改任何单元格、不保存任何文件**

```python
# 还原 + 体检（只碰开关）
import wps_bulk as W
app = W.attach()
with W.State(app):
    pass
print(W.check(app))        # ok=True 才算干净
print(W.unsaved_books(app))  # 顺手清点：谁还没保存
```

也可用 `scripts/wps_com_utils.py` 的 `restore_app_state(app)` / `check_app_state(app)`，二者等价。

## 重写 vs 局部改（动手前先判这一条）

2026-11-18 现场：为了修 4 处排版（表格跨页、副标题换行、列宽折行、章标题孤行），连续 5 次「清空正文 → 整篇重写」，同一份文档被反复重写；用户手工改过的编制人、更新频率被其中一次覆盖，事后要补（坑 69）。

**判定顺序（只有第 1 条允许整篇写）：**

| 情形 | 做法 |
|---|---|
| 首次创建（文件不存在 / 用户明确说"重新生成一版"） | 允许整篇写 |
| 文档已有内容（默认） | **局部改**，禁止 `doc.Content.Delete()` 整篇清空重写 |
| 确实必须整篇重写 | 先 `W.backup_copy(doc)` 另存 `_bak_时间戳` 副本，并在回复里明确告知「正文会被重写，你手改的内容会被覆盖」 |

局部改的四种手段：

```python
# 文字：字符定位替换（WPS 的 Find 会假成功，见坑 1）
doc.Range(start, start + len(旧)).Text = 新

# 段落格式：只改那一段
doc.Paragraphs.Item(i).Format.SpaceBefore = 6

# 表格单元格：定位到单元格 Range 里替换字符，不要整表重建（会丢列宽和手改内容）
cell = doc.Tables.Item(t).Cell(r, c)
cell.Range.Text = cell.Range.Text.replace(旧, 新)

# 页眉页脚
doc.Sections.Item(1).Footers.Item(1).Range.Text = 新
```

写入前先取一次指纹，和脚本预期比对（坑 69）：

```python
stat = W.doc_stat(doc)          # {name, saved, chars, paragraphs, tables, shapes}
print(stat)                     # paragraphs/tables 与预期不符 = 用户手改过 → 局部改或先问
W.guard_saved(doc)              # Saved=False 直接抛错，先问用户
```

## 标准流程 — 文字

> 开关一律交给 `W.State(app)`，禁止手写备份还原（坑 63）。文字组件没有"整块读写"问题，但同样不许手写开关备份还原。

```python
import sys
import pythoncom
import win32com.client as win32
sys.path.insert(0, r"<技能目录>\scripts")
import wps_bulk as W

pythoncom.CoInitialize()
app = win32.GetActiveObject("kwps.Application")   # 挂载用户已开实例

with W.State(app):          # 备份开关 → 关弹窗 → 异常也还原
    # 1. 列出已打开文档，确认目标在前、谁在前台
    for i in range(app.Documents.Count):
        d = app.Documents.Item(i + 1)
        print(d.Name, "| 已保存:", d.Saved)
    active = app.ActiveDocument.Name   # 用户当前正在操作的文档

    # 2. 按名字找到目标文档
    doc = None
    for i in range(app.Documents.Count):
        if app.Documents.Item(i + 1).Name == 目标文件名:
            doc = app.Documents.Item(i + 1)
            break

    # 3. 后台改内容（只用 Range，不 Activate）
    for pos in 命中位置列表从后往前:
        doc.Range(pos, pos + len(旧文本)).Text = 新文本

    # 4. 保存前先判 Saved：为 False 说明用户有未保存改动，先问，不许直接存
    W.guard_saved(doc)      # 用户明确要求"就存我这个半成品"时才传 allow_unsaved=True
    doc.Save()

W.assert_clean(app)         # 体检不通过直接抛错
# 绝不调用 app.Quit()
```

改内容的具体写法（WPS 的 `Find.Execute` 会假成功，必须用字符定位法）见 [references/pits-word.md](references/pits-word.md) 坑 1，或直接用 `scripts/wps_live.py`。

### 排版自检：先看渲染，再定稿（坑 72）

整篇写完**不要马上 Save 定稿**。先导一次 PDF、渲染成 PNG 逐页看，把问题**攒一批**再统一改一次——「改一处 → 重写一次 → 再看」正是 2026-11-18 反复重写 5 次的成因。

```python
pngs = W.export_pdf_png(doc, dpi=110)   # 默认写临时目录，返回 PNG 路径列表
print(pngs)                             # 逐页看：跨页、折行、孤行、列宽、副标题换行
# 一次性改完，再导一次同样几页对照
```

`doc.ExportAsFixedFormat(path, 17)`（17 = `wdExportFormatPDF`）+ PyMuPDF 渲染（AGPL-3.0，见「依赖与许可」），不依赖界面，勿扰模式也能看；未保存的文档也能导。

### 文字里的表格：排版三件套（坑 71）

```python
tbl = doc.Tables.Item(1)
W.keep_table(tbl)                          # 除末行外 KeepWithNext=True，防表头留页底
W.table_widths(tbl, [22, 46, 32])          # 百分比列宽，合计必须 100
W.space_after_table(doc.Paragraphs.Item(12))   # 表后首段：SpaceBefore=6 + FirstLineIndent=24
```

- 只设 `CharacterUnitFirstLineIndent`（按字符）在表格后可能不生效，必须用绝对 `FirstLineIndent` 兜底（12pt 字 = 2 字符 ≈ 24）。**WPS 实测：字符单位设过（=2）后再写 `FirstLineIndent=24` 不生效，读回仍是 21pt**；`space_after_table()` 已先清零字符单位再写绝对磅值。
- 列宽给百分比、不给固定磅值：含"某某某业务管理员"这类 8 字角色名的列**不低于 22%**，否则必折行。
- 改列宽不要整表重建——`Cell.Range.Text` 替换能保住列宽和用户手改内容。

## 标准流程 — 表格

> **这一节是"抄了就对"的模板。读写全部走 `wps_bulk`，不要自己拼 `Cells` 循环。**

```python
import sys
import pythoncom
sys.path.insert(0, r"<技能目录>\scripts")
import wps_bulk as W          # 技能自带 scripts/wps_bulk.py：读写/扫错/开关/切表全在里面

pythoncom.CoInitialize()
app = W.attach()              # 挂载已开 WPS 表格，绝不 Dispatch / Quit

with W.State(app, manual_calc=True):   # 备份→改→还原 5 开关；大批量写入切手动计算（坑 17 / 68）
    # 1. 列出已打开工作簿（COM 读出的名字可能乱码，判空用 W.nm 归一化）
    for i in range(1, app.Workbooks.Count + 1):
        wb = app.Workbooks.Item(i)
        print("Item %d: %s | Sheets: %d | 已保存: %s"
              % (i, W.nm(wb.Name), wb.Sheets.Count, wb.Saved))

    # 2. 定位簿与表（关键字包含匹配，比 Sheets("汇总") 可靠）
    wb = W.book(app, "台账")
    sh = W.sheet(wb, "明细")

    # 3. 整块读：一次 COM 往返。先 bounded()，别直接拿 UsedRange（坑 62）
    addr, n0, n1 = W.bounded(sh)
    data = W.read(sh, addr)
    #   之后所有筛选、计算、拼串都在 Python 里做，不要再碰 COM

    # 4. 整块写：rows 必须是 tuple of tuples（list 会报错，逐格会超时）
    rows = tuple(...)
    mode = W.write(sh, "A2:J%d" % (len(rows) + 1), rows)
    if mode != "bulk":            # 单行多列最容易被 WPS 拒，降级后必须回读（坑 66）
        print("走了降级:", mode, W.read(sh, "A2:J%d" % (len(rows) + 1)))

    # 5. 整块写公式：超过 20 格一律整块，禁止 for 逐格
    fs = tuple(((f"=COUNTIFS(清单!J:J,D{r})",),) for r in range(2, len(rows) + 2))
    W.write_formula(sh, "E2:E%d" % (len(rows) + 1), fs)

    # 6. 删除整行：连续区间一次删 sh.Range("3:5").Delete(-4161)（xlUp）
    #    不连续就先收集行号，从大到小合并成多区域再删，禁止逐行 Delete

    # 6b. 筛选后批量删行：筛「要删的行」→ Subtotal 数可见行核对 → 激活簿+表 → Selection.Delete
    #     筛什么就删什么；筛反了会把要留的删光，且 Undo 救不回来（坑 51 / 54）

    # 6c. 整块搬运（源表已有正确值）：走 Copy/PasteSpecial，不要 W.write 中转（坑 76 / 78）
    W.copy_paste_values(src_sh, "A2:CO45897", sh, "A2")   # 内部已做源/目标双向 Activate
    #     源值带真实文本前缀 ' 的列、或长度 >15 位的数字编码列：
    #     一律整块原样搬，不判断数字、不设 NumberFormat、不转文本、不「修复」（坑 84）
    #     W.write_text 只在「无法整块搬运、必须逐值写入」时才用，不是这类列的默认做法

    # 6d. 贴格式后多出来的行要擦干净：ClearFormats 清不掉行高（坑 74）
    W.trim_extra_rows(sh, first_extra_row=base + N, n_extra=M - N, col_from="A", col_to="P")

    # 7. 强制重算 + 保存（保存前先判 Saved，别把用户的半成品一起存掉）
    app.CalculateFull()   # 动过行数/大面积区域必须全量重算，Calculate() 常等于没算（坑 60）
    W.guard_saved(wb)     # Saved=False 直接抛错，先问用户；"照常写但不代存"传 on_unsaved="warn"
    wb.Save()

name, sel, warn = W.show(app, wb, sh, "A1:J20", unhide=True)
# ↑ 切表 + 选中；隐藏列会自动取消隐藏并告警（坑 67）。取消隐藏后不许 Save
if warn:
    print("必须写进给用户的回复：", warn)
W.assert_clean(app)               # 体检不通过直接抛错，不许报完成
# 绝不调用 app.Quit()
```

**跑之前先自检**：`python scripts/lint_com.py 你的脚本.py`，命中 R1~R8 一律先改。

表格的坑最多（坑 5~68、73~84）。条件格式（数据条实心/渐变、导 PNG 核验，坑 64）、展示可见性（隐藏行列，坑 67）和手动计算开关（坑 68）也在这册。**性能类（坑 5 / 11 / 26 / 44 / 62）已经升格到顶部红线和铁律 1，不用读 references 也必须遵守**；其余坑在 [references/pits-sheet.md](references/pits-sheet.md) 按需读，**涉及筛选+删除必看坑 51 / 54，涉及「我选中的位置」必看坑 73，涉及整块搬运必看坑 76 / 78，看到 e+17 先看坑 84，挂不上必看坑 75**。

### 用户说「我选中的位置 / 这里 / 这块」（坑 73）

**第一步读选区并回显，不要按自己推断的区间动手**：

```python
d = W.selection(app)      # {workbook, sheet, address, row, col, rows, cols, count}
print("「%s」%s，%d 行 %d 列" % (d["sheet"], d["address"], d["rows"], d["cols"]))
```

- WPS 的 `app.Selection` **直接就是 Range**，`Address` 是属性（坑 52）；**没有 `Selection.Type`**，读会抛异常。
- 无选区时返回活动单元格（1×1），不是报错；多选区 `Address` 形如 `$A$1:$C$3,$E$5`，要按 `Areas` 分段。
- 脚本推算的区间与用户选区冲突时，**以用户选区为准**，并把差异说出来。

## 标准流程 — 演示（PPT）

PPT 没有"按文件名精确匹配"的入口（`Presentations` 只按序号取），所以：**先用 `app.ActivePresentation`，找不到目标就遍历 `Presentations` 按 `Name` 比对。**

> PPT 的 app 上只有 `DisplayAlerts` 一个开关，`ScreenUpdating` / `Calculation` / `CutCopyMode` 都不存在（坑 46）。`W.State(app)` 会自动跳过不存在的属性，所以**照样用它，不要手写**。

```python
import os
import sys
import pythoncom
import win32com.client as win32
sys.path.insert(0, r"<技能目录>\scripts")
import wps_bulk as W

pythoncom.CoInitialize()
app = win32.GetActiveObject("kwpp.Application")   # 实测可挂载；wpp.Application 在本机报无效类字符串

with W.State(app):          # PPT 只备份到 DisplayAlerts，其余自动跳过
    # 1. 定位演示文稿（PPT 没有按名字取的口子，只能遍历比对 Name）
    p = app.ActivePresentation
    if p is None or p.Name != 目标文件名:
        p = None
        for i in range(1, app.Presentations.Count + 1):
            cand = app.Presentations.Item(i)
            if cand.Name == 目标文件名:
                p = cand
                break
    assert p is not None, "目标演示文稿没在 WPS 里打开"

    # 2. 取页、取形状（形状优先按 Name 精确取，不要靠序号猜）
    s = p.Slides.Item(页号)
    sh = s.Shapes("标题条")          # 或 for i in range(1, s.Shapes.Count+1): 逐个比对 Name

    # 3. 只改文字：先赋值，再重取 TextRange（旧引用会失效）
    sh.TextFrame.TextRange.Text = "新文字"       # 段落分隔只能用 \r
    r = sh.TextFrame.TextRange                   # ← 必须重取
    r.Font.Size = 20                             # 字号用 Font.Size，不要用 ParagraphFormat

    # 4. 收尾三件套：回读校验 → Save → 导 PNG 肉眼核验
    assert sh.TextFrame.TextRange.Text.startswith("新文字")
    p.Save()
    png = os.path.join(临时目录, "_preview.png")
    s.Export(png, "PNG", 1600, 900)              # 导出有渲染延迟，见坑 49
    open(os.path.join(临时目录, "_log.txt"), "w", encoding="utf-8").write("ok")

W.assert_clean(app)         # 体检不通过直接抛错
# 绝不调用 app.Quit()
```

> ⚠️ **PPT 与表格最大的不同：没有"写进去就一定对"的自动校验。** 表格能回读单元格值、能扫 `#` 错误；PPT 只能靠 `Slide.Export` 导 PNG 用眼睛看。所以 PPT 任务**必须**把「导 PNG 核验」写进收尾步骤，不能省。
>
> PPT 的坑全在 [references/pits-ppt.md](references/pits-ppt.md)（坑 45~50），其中**坑 45（绝不碰 `TextRange.ParagraphFormat`，会零报错摧毁整页文本渲染）是全局最高危规则**；与文字/表格的差异速查表见 [references/api-matrix.md](references/api-matrix.md)。

## 工程实践（写脚本、分段、收尾展示）

- **PowerShell 环境一律"写 .py 文件 + 重定向 + read_file"**：PowerShell 不支持 heredoc，内联 `python -c` 里的中文会乱码。可靠模式是 `python _tmp_xxx.py > _tmp_xxx_console.txt 2>&1`，脚本自己把结果写进 UTF-8 文件，再用 `read_file` 读。
- **大任务拆"体检 / 执行 / 校验"三段脚本**：每段独立 `try/finally` 还原 5 个开关。出错时能定位是哪一段，不会因为执行段崩了连校验都没跑。
- **收尾要给用户"切表 + 选中区域"**：勿扰只管过程中别抢焦点，最后一步仍应 `wb.Activate()` + `sh.Activate()` + `Select()` 把改动亮出来，否则用户不知道东西在哪（要用户同意才做）。**展示前先查隐藏行列**——选中一列 `Hidden=True` 的区域，用户屏幕上什么都没有（坑 67）。

- **表格脚本一律 import 技能自带 `scripts/wps_bulk.py`**：把「挂载 → 找簿找表 → 整块读写 → 扫错 → 还原开关 → 切表」固化掉，**函数体本身就是坑 44 / 62 的正确写法**，用它就不存在逐格问题。`import sys; sys.path.insert(0, r"<技能目录>\scripts"); import wps_bulk as W`。函数契约见 [references/ops-workflow.md](references/ops-workflow.md)。
- **运行前必须过 lint**：`python scripts/lint_com.py 你的脚本.py`，命中 R1~R8 先改再跑。这是唯一能自动发现「又写了逐格」的关卡，别靠自觉。

详见 [references/ops-workflow.md](references/ops-workflow.md)。

## 坑库索引（细节按需读对应分册）

> **读法**：本技能刻意做成「入口薄 + 分册厚」。**性能红线已经全部前置到顶部红线和六条铁律，不读分册也必须遵守**；分册只在「出错了要查为什么」时才读。别把「按需读」理解成「可以跳过红线」。

- **文字 → [references/pits-word.md](references/pits-word.md)**（坑 1~4、69~72）：Find.Execute 假成功与字符定位法 · 整段赋值污染格式 · os.replace 跨盘失败 · 旧版 .doc 字节校验 · **整篇重写覆盖用户手改（69）** · **DisplayAlerts 是 -1/-2/0 不是 True/False（70）** · **表格排版三件套（71）** · **排版自检先导 PDF PNG 攒批改（72）** 字节校验
- **表格 → [references/pits-sheet.md](references/pits-sheet.md)**（坑 5~68、73~84 + 建表经验）：逐格读写都慢、批量 Range（5/26/44）· ClearContents 连公式清/留空行（6/7）· Range.Sort 不生效改 Sort 对象（8）· sheet 名乱码用序号（9）· 写公式后 Calculate（10）· 数据在 WPS 内部流转 + 手法 1 四硬限制「筛含表头、抄不含表头、同会话 Copy、回读落点」（11）· 贴前校对表头（12）· 公式行数跟数据走（13）· 动态数组固化覆盖溢出区（14）· 特多区域 SpecialCells 删行静默失败（15）· UsedRange 黏旧值（16）· 大批量切手动计算（17）· 簿序号漂移（18）· 跳过 ~$ 锁文件（19）· 筛选态只清可见行（20）· Worksheet.Copy 吞参数（21）· Interior.Color 是 BGR 且要回读（22）· 去外链删前缀变 #REF!（23）· 写入回读再 Save（24）· 读也走挂载 COM（25）· 双值文本 #VALUE!（27）· NumberFormat 整区单串（28）· 跨源数字归一化（29）· 名字含 \xa0 要容错（30）· 跨表公式用真实 sheet 名（31）· 省 token 批量取数（32）· 绝对引用不随粘贴偏移（33）· WrapText 撑行高（34）· PowerShell $ 插值（35）· RPC_E_CALL_REJECTED 重试（36）· 扫 .Text 找错误值（37）· 找簿判空（38）· 业务口径先找现成台账（39）· 跨脚本粘贴贴空（40）· 行数看 Area 跨度（41）· 复现按真实文件形状（42）· 簿名/sheet 顺序不可靠（43）· 筛什么删什么 + Subtotal 核对 + Undo 不可靠（51）· Address 是属性不是方法（52）· 多条件 AutoFilter 用 VARIANT（53）· Select/Delete 前先激活簿表（54）· Sheets.Item 按当前簿取（55）· UsedRange 会崩（56）· 关掉外链源簿整列 #REF!（57）· 整块转值先分口径（58）· SaveAs 前后比对 size+mtime（59）· CalculateFull 才全量（60）· 错误值按比例对照基线（61）· UsedRange 可能是整列，取值前先 bounded（62）· **示例代码即规范，示例写错等于规则作废（63）** · 数据条实心/渐变与 Excel 文档相反，必须导 PNG 核验（64）· 属性全失是类型库缓存坏了，不是 WPS 卡死（65）· 单行多列 tuple 赋值抛 DISP_E_EXCEPTION，写入要降级（66）· 展示前不查隐藏行列等于用户什么都没看到（67）· State 默认把 Calculation 拨回自动，大批量写入要 manual_calc=True 且保存前 CalculateFull（68）· **「我选中的位置」先读 selection()，WPS 没有 Selection.Type（73）** · **贴格式后多出的行要 ClearFormats + 对齐下一行行高（74）** · **WPS 只注册第一个表格实例，第二个挂不上且 et.Application 已失效（75）** · **Value 赋值吃掉真实文本前缀 `'`（76，仅 write 路径；搬运走 copy_paste_values）** · **General 下写 18 位纯数字转科学计数法不可逆（77，仅逐值写入时）** · **源值格式零干预：不设 @、不转文本、不改格式，只整块原样搬（84）** · **Copy 后不 Activate 目标表会贴残留剪贴板且零报错（78）** · **取消隐藏不许改列宽，COM `ColumnWidth` 与 XML `width` 恒差 0.625（79）** · **删主表行后跨 sheet 公式集体失真，要从母版 CalculateFull 后整块固化并逐格比对（80）** · **删行/筛选后 `End(xlUp)` 漏读，核行数统一用 CountA / CountIf（81）** · **win32com 返回的已是 Python `str`，写 `.Split()` / `.Trim()` 会 AttributeError 且整批静默失败（82）** · **`State` 收尾还原用户原值会被 `check()` 判成脏，v23 起改回「默认状态」+ 差异告警（83）**
- **演示 → [references/pits-ppt.md](references/pits-ppt.md)**（坑 45~50）：绝不碰 ParagraphFormat（45）· 不支持属性清单（46）· GroupItems 绝对坐标（47）· BoundHeight 边界（48）· Export 渲染延迟（49）· VerticalAnchor 改 Height（50）· 纯净重建法

## 自检（仅勿扰模式）：怎么证明"没打扰用户"

操作前后各采一次前台窗口标题，比对是否变化：

```python
import win32gui
win32gui.GetWindowText(win32gui.GetForegroundWindow())
```

再对比用户文档的内容指纹、字数、`Saved` 状态、`Selection.Start`：

- 内容指纹和字数不变 → 没改到用户的文档
- `Saved` 不变 → 没触发保存、没清掉用户的未保存标记
- 前台窗口标题不变 → 没抢焦点

`Selection.Start` 只作参考：字数没变时光标的位移一般是用户自己在动，不要轻易归因到自己的脚本。

**例外**：本次若用到 `Selection.Delete`（整行/整块删除，见 [references/pits-sheet.md](references/pits-sheet.md) 坑 54），前台窗口标题变化是**预期内**的——这步必须先激活簿表，要在汇报里主动说明"这一步抢了焦点"，不要假装全程勿扰。

## 任务收尾清单（每次挂载式编辑都要过）

- [ ] 目标区域回读校验通过；错误值数量/比例与基线一致（**不要求归零**，见 [references/pits-sheet.md](references/pits-sheet.md) 坑 24 / 37 / 61）
- [ ] **读写与验收脚本**均已改为整块批量（不逐格 `Cells`，见坑 44 / 62），且 `scripts/lint_com.py` 检查通过
- [ ] 修改期间 `Calculation` 已设手动（用 `State(app, manual_calc=True)`，不手写，坑 68），完成后统一 `CalculateFull()` 再还原（坑 60）
- [ ] 关键数据勾稽一致（分项合计 = 总计行）
- [ ] **（文字·改已有文档）没有 `doc.Content.Delete()` 整篇重写**；确需重写已 `W.backup_copy(doc)` 并在回复里说明会覆盖手改（坑 69）
- [ ] **（文字·整篇写）已 `W.export_pdf_png` 导 PNG 逐页看过，问题攒一批改一次**（坑 72）
- [ ] **（PPT）全程未碰 `TextRange.ParagraphFormat`，段落分隔只用 `\r`**（见 [references/pits-ppt.md](references/pits-ppt.md) 坑 45）
- [ ] **（PPT）已 `Slide.Export` 导 PNG 并肉眼核验排版**（见坑 48 / 49）
- [ ] 已 `wb.Save()` / `p.Save()` 且 `Saved == True`
- [ ] 未调用 `app.Quit()`
- [ ] 未关闭、未保存其他工作簿（关别人的簿会让跨簿公式变 `#REF!`，见坑 57）
- [ ] 筛选后批量删行前已 `Subtotal` 核对可见行数（坑 51）
- [ ] 另存为新文件时：目标路径已判空、`FileFormat=51`、源文件 `size+mtime` 未变（坑 59）
- [ ] **整块搬运后已比对差异数**，不是只看函数没报错（`copy_paste_values` 快得不正常 = 贴错了，坑 78）
- [ ] **源值带 `'` 或长度 >15 位的列，未被主动设 `NumberFormat`、未转文本、未重写**；比对差异看 `.Value` 字符串长度，不看 `.Text`（坑 84）
- [ ] **删过主表行时**：其他 sheet 引用主表的公式已从母版 `CalculateFull` 后整块 `PasteSpecial(-4163)` 固化，且副本 vs 母版逐格 `W.diff` 差异为 **0**（坑 80）
- [ ] **核行数没用 `End(xlUp)`**（删行/筛选后会漏读），统一 `WorksheetFunction.CountA / CountIf`，`"<>"` 条件已排除空单元格（坑 81）
- [ ] **贴过格式的多余行已 `W.trim_extra_rows` 擦干净**（边框/加粗/行高，坑 74）
- [ ] **挂不上时没有 `Quit()` 任何实例**，改走只读或请用户处理（坑 75）
- [ ] **开关体检**：`W.assert_clean(app)` 通过（DisplayAlerts=True / ScreenUpdating=True / Interactive=True / Calculation=-4105 / CutCopyMode=0）；开工时本就不是默认值的，`State` 会打印差异告警，照实说明（坑 83）
- [ ] **工作簿清点**：`W.unsaved_books(app)` 已看，与开工时比对，确认无文件被关、无他人未保存改动被误存
- [ ] **展示可见性**：`W.hidden_axes(sh, addr)` 已查 / `W.show(..., unhide=True)` 返回的告警已写进给用户的回复；取消隐藏后未 `Save()`（坑 67）；**取消隐藏前后逐列回读 `ColumnWidth` 一致**，没有顺手改列宽（坑 79）
- [ ] **（改过数据条）已 `W.export_png` 导 PNG 肉眼确认是实心**，没只信回读值（坑 64）
- [ ] `restore_app_state(app)` 已执行（等价于 `with W.State(app)` 正常退出）
- [ ] `check_app_state(app)` 返回空列表
- [ ] 向用户说明：改了哪个文件、哪些区域、备份在哪、有什么待确认项

## 配套脚本

`scripts/wps_live.py` 是文字文档的命令行封装：

```
python wps_live.py list                                  # 列出已打开文档，标出谁在前台
python wps_live.py info   "<文档名>"                      # 页数/字数/字体摘要
python wps_live.py dump   "<文档名>" [--text-only]        # 导出全部段落（含表格）
python wps_live.py find   "<文档名>" "<关键词>"            # 定位关键词
python wps_live.py replace "<文档名>" "<旧>" "<新>" [--save]   # 后台替换，默认只预演不保存
```

脚本默认**不保存**，确认没问题再加 `--save`。运行前确保系统 Python 已装 `pywin32`。

**表格操作不写裸 COM，走技能自带模块 `scripts/wps_bulk.py`**（不是命令行，是 import 用的函数库）：

```python
import sys; sys.path.insert(0, r"<技能目录>\scripts")
import wps_bulk as W

app = W.attach()                       # 多 ProgID 尝试链（ket 优先），绝不 Dispatch/Quit（坑 75）
print(W.selection(app))                # 用户说「选中的位置」先读它并回显（坑 73）
with W.State(app, manual_calc=True):   # 5 开关进入备份-改，收尾还原成 WPS 默认状态（坑 68/83）
    wb = W.book(app, "台账")            # 按关键字找簿
    sh = W.sheet(wb, "明细")            # 按关键字找表
    addr, n0, n1 = W.bounded(sh)       # UsedRange 有界化（坑 62）
    data = W.read(sh, addr)            # 整块读，一次 COM 往返
    W.write(sh, "A2:J201", rows)        # 整块写
    W.write_text(sh, "K2:K201", vals)   # 仅在必须逐值写入时用；整块搬运优先 copy_paste_values（坑 84）
    W.write_formula(sh, "E2:E201", fs)  # 整块写公式
    W.copy_paste_values(sh, "B2:M31", sh2, "S2")    # 整块搬运：严格 Activate 顺序（坑 76 / 78）
    W.trim_extra_rows(sh, 101, 2, "A", "P")         # 贴格式后擦掉多余行（坑 74）
    W.unmerge_write_merge(sh, "T2:AD3", rows, ["T2:AD2", "T3:AD3"])  # 拆-写-并
    print(W.scan(sh, addr))            # 扫字面 # + 真实错误码（-2146826246 → #N/A）
    print(W.diff(a, b))                # 两块数据纯 Python 比对
    W.databar_solid(sh, "D1:H24")      # 数据条改实心（WPS 里 0=实心）+ 去中轴（坑 64）
    W.export_png(sh, "D1:H24", png)    # 导 PNG 肉眼核验实心/渐变
    print(W.hidden_axes(sh, "AD11:AM11"))   # 查隐藏列/行，展示前必查（坑 67）
    print(W.fix_zero_col_width(sh.Range("A1:J20")))  # 取消隐藏后：只给宽度为 0 的列补默认宽（坑 79）
    W.set_col_width(sh, "G", 12.5)          # 按 XML width 语义设列宽（内部扣 0.625）；要隐藏传 hidden=True
W.show(app, wb, sh, "A1:J20", unhide=True)   # 切表 + 选中；隐藏列自动取消隐藏并告警
W.assert_clean(app)                    # 收尾体检，不通过直接抛错
W.guard_saved(wb)                      # 保存前判 Saved，False 直接抛错
W.unsaved_books(app)                   # 清点所有未保存的簿
```

`W.write` 返回 `'bulk' / 'row' / 'cell'`：不是 `'bulk'` 就说明走了降级，必须回读核对（坑 66）。`W.guard_saved(wb, on_unsaved="warn")` 只告警不中断，用于「照常写、但不替用户保存」。`W.show(...)` 返回 `(sheet名, 选区地址, 告警文本)`，告警非空必须写进给用户的回复（坑 67）。`unhide=True` 只把 `EntireColumn.Hidden` 拨回 `False`、**不碰列宽**（隐藏列本来就没丢宽度，取消隐藏自然恢复原宽），只有宽度确实为 0 的列才由 `fix_zero_col_width` 兜底补 8.43（坑 79）。

**`W.copy_values` 已废弃**（没做 Activate，大区域会贴残留剪贴板且零报错，坑 78）：内部已转调 `W.copy_paste_values` 并打印废弃提示，旧脚本行为被就地修好，但新脚本请直接用 `copy_paste_values`。`copy_paste_values` 返回 `(行数, 列数)`，`verify=True` 时目标首格为空会抛 `RuntimeError`（**仅贴值 / 全部才校验首格；`paste_type=-4122` 只贴格式，不校验**）。

文字（Word）侧同样走 `wps_bulk`，不要自己写 Range 循环：

```python
print(W.component(app))                 # 'word' / 'excel' / 'ppt'（不看会伪装的 app.Name）
stat = W.doc_stat(doc)                  # {name, saved, chars, paragraphs, tables, shapes}
bak  = W.backup_copy(doc, tag="v1")     # 整篇重写前另存 _bak_时间戳 副本（不动当前路径）
pngs = W.export_pdf_png(doc, dpi=110)   # 导 PDF 渲染 PNG，排版自检（坑 72）
W.keep_table(doc.Tables.Item(1))        # 整表防跨页（坑 71）
W.table_widths(doc.Tables.Item(1), [22, 46, 32])   # 百分比列宽，合计必须 100
W.space_after_table(doc.Paragraphs.Item(12))       # 表后首段：SpaceBefore=6 + FirstLineIndent=24
```

`scripts/lint_com.py` 是**逐格读写静态检查器**，运行前必跑：

```
python scripts/lint_com.py 你的脚本.py      # 命中返回 1，并给出改法
python scripts/lint_com.py scripts/*.py     # 批量
```

判定：**R1** 循环内 `Cells(` / **R2** 循环内逐行 `Rows(i).Delete`/`Insert`/`Copy`/`PasteSpecial` / **R3** 循环内逐格写 `Range(...).Value`/`.Value2`/`.Formula = ` / **R4** 全文 `Cells(` 超 8 次且无整块 Range 地址 / **R5** 循环内读 `.Text`/`.Formula`（PPT 的 `TextFrame.TextRange.Text` 链不算） / **R6** 手写 app 开关：`bak = app.X`、`app.X = `、`setattr(app, "X", )`——State 块**外**裸写是漏还原、块**内**重复手写是白干，两种都命中 / **R7** 有 `Save`/`SaveAs`/`SaveAs2` 调用却没有 `check(`/`assert_clean(` 调用（写在注释或字符串里不算）。R6 / R7 是硬失败，不允许豁免。确需逐格（<20 格）在该行末尾加 `# noqa:cells`。另有**提示级 W2**（不影响退出码）：`NumberFormat` 与 `write` / `write_text`（或逐值 `Value =`）同时出现即提醒「源表已有正确值优先 `copy_paste_values`，不要顺手设格式」（坑 84）。它只读源码不连 WPS，零副作用，可以放心在动手前跑。

演示（PPT）同样没有命令行封装，按「标准流程 — 演示（PPT）」的骨架写脚本；动手前先看 [references/pits-ppt.md](references/pits-ppt.md) 坑 45~50 和差异速查表。

`scripts/wps_com_utils.py` 是表格挂载脚本的公共函数库，写脚本时优先复用（见强制规则 C、坑 29 / 36 / 37 / 38 / 40 / 41 / 44）：

```python
from wps_com_utils import (rtry, wb_by, scan_errors, restore_app_state,
                           check_app_state, norm, filter_move)

rtry(lambda: app.Workbooks.Count)        # COM 调用套重试，防 RPC_E_CALL_REJECTED
w = wb_by(app, "台账")                    # 按名找工作簿（容错 \xa0 / 全角空格），返回 None 要判空
bad = scan_errors(sh, 36, 1, 63, 20)     # 扫区域错误值，返回 [(r, c, "#N/A"), ...]
restore_app_state(app)                   # 5 个 app 级开关全部拨回默认
check_app_state(app)                     # 返回 [(属性, 当前值, 期望值)]，空列表 = 正常
norm(v)                                  # 跨源比对前归一化：数字 round(,6) 转 str，空值统一 ""
n = filter_move(app, sh, tgt, fld=6, val="华东", r_end=301,
                r_start=2, paste_cell="A3", col_last="I", expect_n=60)
# ↑ 筛选后整块搬运：A1 起筛（含表头）、A2 起抄（不含表头）、同会话 Copy、
#   按 Area 跨度算真实行数、粘贴后回读落点自检；任一条不过直接抛错，不会静默错位
```

## 依赖与许可

| 依赖 | 用途 | 是否必需 | 许可证 | 安装 |
|---|---|---|---|---|
| [pywin32](https://pypi.org/project/pywin32/) | COM 挂载 WPS（`win32com` / `pythoncom`），本技能的运行时基础 | **必需** | PSF-2.0（宽松，可商用可分发） | `pip install "pywin32>=306,<312"` |
| [PyMuPDF](https://pypi.org/project/PyMuPDF/) | **仅** `export_pdf_png` 把导出的 PDF 渲染成 PNG（排版自检，坑 72 / 64） | 可选 | **AGPL-3.0** | `pip install "pymupdf>=1.23,<2"` |

一次装齐：`pip install -r requirements.txt`。

**许可边界（务必读完再用）**：

- 本技能**不打包、不内嵌、不分发** PyMuPDF 的代码或二进制，只在你自己机器上用 pip 装。这个 skill 目录里没有任何第三方库副本。
- PyMuPDF 采用 **AGPL-3.0**：如果你把「调用 PyMuPDF 的能力」作为网络服务对外提供，AGPL 会要求你开源对应服务端代码。**内部自用、本地跑脚本不受影响。**
- 不想接触 AGPL：不用 `export_pdf_png` 即可，其余功能（读写/搬运/格式/筛排）**零依赖 PyMuPDF**；要保留排版自检也可以自己装 `pdf2image + poppler` 替掉这一步，本技能不做适配。
- 版本区间用 `>=x,<y` 而不是 `==`：锁死小版本会让别人的环境装不上，锁大版本已足够挡 breaking change。

## 已知代价

改动期间（尤其 `Save()`）WPS 进程会被 COM 调用占用，用户敲键盘可能有极短的顿感。这是 WPS 单进程 COM 的固有代价，改的内容越多、文档越大，占用越久。把操作切成小步、只保存必要的文档，可以把影响压到最小。
