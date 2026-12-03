# 工程实践 · 写脚本 / 分段 / 收尾展示

> wps-live-edit 参考分册。讲"怎么把挂载式编辑跑稳"，坑的细节见 pits-word.md / pits-sheet.md / pits-ppt.md。

## 1. PowerShell 环境一律"写 .py 文件 + 重定向 + read_file"

PowerShell 不支持 heredoc（`<<'PY'` 直接 `ParserError`），内联 `python -c "..."` 里的中文会乱码，长脚本还容易被引号吃掉。

可靠模式：

```
python _tmp_xxx.py > _tmp_xxx_console.txt 2>&1
```

脚本里自己把结果写进 `_tmp_xxx_out.txt`（`encoding="utf-8"`），再用 `read_file` 读——中文完整、行号清晰、可回溯。

相关坑：坑 35（PowerShell 内联 `python -c` 时公式里的 `$` 会被插值）。

## 2. 大任务一律"采集 / 执行 / 校验"三段脚本分离

每个动作拆成三段，每段独立 `with W.State(app):` 包住（大批量段写 `State(app, manual_calc=True)`，坑 68）：

| 段 | 例子 | 参考耗时 |
|---|---|---|
| 体检 | `_tmp_n105_precheck.py`：查目标是否存在、记录源文件 `size+mtime`、列出已开簿 | 0.9s |
| 执行 | `_tmp_n106_saveas.py`：单动作 + 前后取证 | 6.9s |
| 校验 | `_tmp_n107_verify.py`：回读公式分布、关键数值、错误值、切表展示 | 13.0s |

文字类任务多一段：**排版校验**——`W.export_pdf_png(doc)` 导 PDF 渲染 PNG 逐页看（坑 72），问题攒一批再改一次。

好处：出错时能精确知道是哪一段、哪一步；不会因为"执行段崩了"连校验都没跑。

## 3. 给用户看的收尾要"切表 + 选中区域"

```python
# 一行搞定，且自带隐藏行列告警（坑 67）
name, sel, warn = W.show(app, wb, sh, "A1:AA28", unhide=True)
if warn:
    print("必须写进给用户的回复：", warn)
```

勿扰模式只管**过程中**别抢焦点，**最后一步仍应显性展示**（用户同意时），否则用户不知道东西在哪。

注意：这一步与「勿扰模式不碰 `Selection`」的取舍——**过程静默、收尾展示**，且收尾展示前要告诉用户"我现在要切到你的表格上"。

## 固定模块 `scripts/wps_bulk.py`（技能自带）

同一个任务里写过 38 个临时脚本、几乎每个都重造"挂载 → 找簿找表 → 整块读写 → 扫错 → 还原开关 → 切表"，重复写就重复犯错（坑 44 犯两次、坑 62 犯两次）。把底层固化成一个模块，脚本第一行就 import，不现写底层读写。

```python
import sys
sys.path.insert(0, r"<技能目录>\scripts")
import wps_bulk as W

app = W.attach()                        # 多 ProgID 尝试链（ket 优先），绝不 Dispatch / Quit（坑 75）
print(W.selection(app))                 # 用户说「选中的位置」先读并回显（坑 73）
wb  = W.book(app, "台账")                # 按名字关键字找工作簿
sh  = W.sheet(wb, "明细")                # 按名字关键字找 sheet

with W.State(app, manual_calc=True):    # 备份-改-还原 5 开关；大批量切手动计算（坑 68）
    addr, n0, n1 = W.bounded(sh)        # UsedRange 有界化（坑 62）
    blk = W.read(sh, addr)              # 一次 COM 往返
    W.copy_paste_values(src_sh, "B2:M31", sh, "S2")   # 整块搬运（坑 76 / 78）
    W.write_text(sh, "K2:K201", vals)   # 仅在必须逐值写入时；整块搬运优先 copy_paste_values（坑 84）
    W.trim_extra_rows(sh, 101, 2, "A", "P")           # 贴格式后擦多余行（坑 74）
    print(W.scan(sh, addr))             # {'####(列宽)': n, '#N/A': n}
    app.CalculateFull()                 # 手动计算期间保存前必须全量重算（坑 60）
    print(W.check(app))                 # 收尾体检，ok=True 才算干净

W.show(app, wb, sh, "A1:J20")           # 切表 + 选中，显性收尾
```

> 旧版这里写的是「项目内常驻模块 + 绝对路径」。v16 起模块随技能一起发（`scripts/wps_bulk.py`），通用、无业务词、无需外部路径，`import` 前只需把技能 `scripts` 目录加进 `sys.path`。

| 函数 | 作用 | 对应坑/规则 |
|---|---|---|
| `attach(progid=None, heal=True)` | 挂载已开 WPS 表格实例；`progid=None` 时按 `TABLE_PROGIDS`（ket → Excel → KET → et）逐个试，全失败抛错并带最后一次错误；探针读 `Workbooks.Item(1).Name` 失败时自动重建类型库缓存重挂 | 铁律 1（不 Dispatch）/ 坑 65 / **坑 75** |
| `selection(app)` | 读用户当前选区，返回 `{workbook, sheet, address, row, col, rows, cols, count, text}`；WPS 的 `Selection` 直接是 Range，**没有 `.Type`** | **坑 73** |
| `nm(s)` | 清 NBSP / 全角空格后去空白，用于名字比对 | 坑 30 |
| `book(app, kw)` / `sheet(wb, kw)` | 按关键字找簿 / 表 | 坑 38 / 43 / 55 |
| `read(sh, addr)` / `write(sh, addr, rows)` | 整块读回 / 整块写入；`write` 失败自动降级（整块→按行→按格，默认上限 200 格），返回 `'bulk'/'row'/'cell'` | 坑 5 / 26 / 44 / **66** |
| `write_text(sh, addr, rows)` | 先 `NumberFormat='@'` → 写值 → 还原原格式；防 18 位纯数字转科学计数法。**仅限无法整块搬运、必须逐值写入时**；源表已有正确值一律 `copy_paste_values`，不设格式 | **坑 77 / 84** |
| `write_formula(sh, addr, fs)` | 整块写公式 | 坑 11 |
| `copy_paste_values(src_sh, src, dst_sh, dst, paste_type=-4163, verify=True)` | 整块搬运：源簿/源表 Activate → Select → Copy → 目标簿/表 Activate → Select → PasteSpecial；`CutCopyMode` 归零；首格非空校验只对贴值/全部（-4163/-4104），`-4122` 只贴格式不校验。返回 `(行数, 列数)` | **坑 76 / 78** |
| `copy_values(...)` | **已废弃**：内部转调 `copy_paste_values` 并打印废弃提示（旧调用行为被就地修好） | **坑 78** |
| `trim_extra_rows(sh, first_extra_row, n_extra, col_from="A", col_to="P", ref_row=None)` | 格式尾插后擦多余行：`ClearFormats` + 行高对齐「多余区下一行」；`n_extra<=0` 直接返回 0 | **坑 74** |
| `unmerge_write_merge(sh, addr, rows, merges)` | 拆合并 → 写值 → 恢复合并 | 标题行整块粘贴 |
| `bounded(sh, max_rows)` | `UsedRange` 截断，防整列 | 坑 62 |
| `scan(sh, addr=None)` | 整块扫字面 `#` 与真实错误码（`-2146826246 → #N/A`）；WPS 多格 `.Text` 返回 `None`，故读 `.Value`；`addr=None` 自动 `bounded` | 坑 37 / 44 / 62 |
| `diff(a, b, tol)` | 两块 tuple 逐格比对（内存里） | 零差异验收 |
| `component(app)` | 返回 `'word' / 'excel' / 'ppt' / ''`：按 `Documents`/`Workbooks`/`Presentations` 判断，**不看 `app.Name`**（会伪装） | 坑 65 / 70 |
| `doc_stat(doc)` | 文字文档指纹 `{name, saved, chars, paragraphs, tables, shapes}`，写入前后各取一次判断用户是否手改过 | 坑 69 |
| `backup_copy(doc, tag=None)` | 优先 `SaveCopyAs` 另存 `原名_bak_时间戳` 副本，**不改变当前文档路径**；WPS 12.0 的 `SaveCopyAs` 实测抛「发生意外」，已带磁盘 `shutil.copy2` 兜底（要求 `Saved` 为 True/1，有未保存改动或读不出 Saved 直接报错）。整篇重写前必调 | 坑 69 |
| `export_pdf_png(doc, pdf_path=None, png_dir=None, dpi=110, pages=None)` | `ExportAsFixedFormat(path, 17)` + PyMuPDF 渲染 PNG，返回路径列表；排版自检用 | 坑 72 |
| `keep_table(tbl, keep_last=False)` | 整表 `KeepWithNext=True`，末行关掉（2 次 Range 调用，不逐行） | 坑 71 |
| `table_widths(tbl, pcts)` | `PreferredWidthType=2` + 百分比列宽；长度/合计校验不过直接抛错 | 坑 71 |
| `space_after_table(par, before=6, first_indent=24)` | 表后首段：`SpaceBefore` + 绝对 `FirstLineIndent` 兜底 | 坑 71 |
| `State(app, manual_calc=False, screen_off=False)` | `with` 包住，备份**全部存在的** 5 开关 → 关弹窗 → 退出按 WPS 默认状态还原（异常路径也还原，PPT 缺失属性自动跳过）；`manual_calc=True` 进入切 `-4135` 手动计算、`screen_off=True` 进入关刷新，**退出都按 WPS 默认状态还原，不是还原开工原值**（坑 83）；默认参数与 v18 一致 | 强制规则 A / 坑 63 / 坑 68 |
| `check(app)` | 收尾体检，返回 dict 含 `ok` 与 `component`；**按组件判 `DisplayAlerts`**（文字 -1/-2/0、演示 1/2、表格 True/False），只检查实际存在的属性 | 强制规则 A / 坑 70 |
| `assert_clean(app)` | 体检不过直接抛错，收尾必调 | 强制规则 A / 坑 63 |
| `unsaved_books(app)` | 列出所有 `Saved=False` 的簿，收尾清点用 | 坑 63 |
| `guard_saved(obj, allow_unsaved=False, on_unsaved="raise")` | 工作簿 / 文字文档 / 演示文稿都行；`Saved` 为 `False` **或 0**（PPT 返回 0/1）时抛错（用户有未保存改动，先问）；`on_unsaved="warn"` 只告警不中断（照常写、不代存） | 坑 63 / 69 |
| `show(app, wb, sh, addr, unhide=False)` | 切表 + 选中 + 清 `CutCopyMode`；先查隐藏行列，命中打印告警，返回 `(sheet名, 选区, 告警文本)`；`unhide=True` 临时取消隐藏（**不许 Save**） | 收尾展示 / 坑 67 |
| `hidden_axes(sh, addr)` | 返回 `(隐藏列字母列表, 隐藏行号列表)`，展示前必查 | 坑 67 |
| `databar_solid(sh, addr)` | 数据条改实心（WPS：`0`=实心）+ `AxisPosition=2` 去中轴；`fcs.Item(i)` 失败退 `fcs(i)`；`Count>0` 却一个都没命中、或个别失败时**必须打印告警**，不许静默返回 0 | 坑 64 / P2 |
| `export_png(sh, addr, path)` | 区域导 PNG 肉眼核验（`CopyPicture` + `Chart.Export`，临时图表 `finally` 删除） | 坑 64 |
| `Timer()` | `with` 计时，`.sec` 取秒 | 性能自查 |

**关键点**：模块里每个对外函数只做一次 Range 级 COM 调用，逐格循环在结构上写不出来——"记得坑 44"就不需要了，默认路径本身就是对的。

## 4. 运行前必过静态检查：`scripts/lint_com.py`

再好的模块也拦不住「绕过模块自己写」。所以在跑脚本之前加一道自动关卡：

```
python scripts/lint_com.py 你的脚本.py        # 命中返回 1，并打印改法
python scripts/lint_com.py scripts/*.py       # 批量
```

用 AST 静态扫描，不连 WPS、不执行任何操作、零副作用。只读 `.py` / `.pyw`（入参先 `os.path.realpath` 规范化，目录会被跳过）。判定规则：

| 规则 | 命中 | 后果 |
|---|---|---|
| R1 | `for` 循环内出现 `Cells(...)` | 逐格读写（坑 5 / 11 / 44） |
| R2 | 循环内 `Rows(i).Delete()` / `Insert()` / `Copy()` / `PasteSpecial()` | 逐行增删（坑 15 / 51） |
| R3 | 循环内逐格写 `Range(...).Value` / `.Value2` / `.Formula = ` | 逐格写（坑 5 / 26 / 44） |
| R5 | 循环内读 `.Text` / `.Formula`（**PPT 的 `TextFrame.TextRange.Text` 链不算**） | 逐格取值（坑 11 / 37） |
| R4 | 全文 `Cells(` >8 次且无整块 `Range` | 疑似逐格拼装 |
| **R6** | 手写 app 开关（`bak = app.X` / `app.X =` / `setattr(app, "X", )`）：State 块**外**裸写 = 漏还原，State 块**内**重复手写 = 白干，**两种都命中** | **硬失败**，改用 `with State(app):`；要手动计算用 `State(app, manual_calc=True)`（坑 63 / 68） |
| **R7** | 有 `Save` / `SaveAs` / `SaveAs2` 调用，但全文无 `check(` / `assert_clean(` 调用（**写在注释或字符串里不算**） | **硬失败**，保存前后必须体检 + 先判 `wb.Saved`（坑 63） |
| **R8** | 调用了 .NET / VBA 风格方法名：`.Split(` / `.Trim(` / `.Substring(` / `.ToUpper(` / `.ToCharArray(` / `.PadLeft(` / `.StartsWith(` … | `win32com` 返回的已是 Python `str`，这些方法不存在 → `AttributeError`；在 `try/except` 循环里会被吞掉、**整批静默失败**（坑 82）。一律用小写同名方法。**`.Replace(` 不查**，因为 `Range.Replace(...)` 是真实 WPS API |
| **W2** | 全文同时出现 `NumberFormat` 与 `write(` / `write_text(` / 逐值 `Value =` | **提示级**（不失败）：逐值写入长数字前先确认是否真有必要；源表已有正确值时优先 `copy_paste_values`，且不要顺手设格式（坑 84） |

**R6 / R7 不给豁免**（`# noqa:cells` 只对 R1~R5 / R8 生效），出现就是写法不对。

确有必要逐格（<20 格）时，在该行末尾加 `# noqa:cells` 显式豁免，并在汇报里说明格数——**豁免要留痕，别图省事**。

这条关卡的意义：把「记得别逐格」从**自觉**变成**可验证**。AI 自己跑一遍就知道有没有犯，用户也能一眼看到检查结果。
