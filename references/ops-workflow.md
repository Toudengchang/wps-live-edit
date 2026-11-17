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

每个动作拆成三段，每段独立 `try/finally` 还原 5 个 app 级开关：

| 段 | 例子 | 参考耗时 |
|---|---|---|
| 体检 | `_tmp_n105_precheck.py`：查目标是否存在、记录源文件 `size+mtime`、列出已开簿 | 0.9s |
| 执行 | `_tmp_n106_saveas.py`：单动作 + 前后取证 | 6.9s |
| 校验 | `_tmp_n107_verify.py`：回读公式分布、关键数值、错误值、切表展示 | 13.0s |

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

app = W.attach()                        # 挂载已开 WPS，绝不 Dispatch / Quit
wb  = W.book(app, "台账")                # 按名字关键字找工作簿
sh  = W.sheet(wb, "明细")                # 按名字关键字找 sheet

with W.State(app):                      # 自动备份-修改-还原 5 开关
    addr, n0, n1 = W.bounded(sh)        # UsedRange 有界化（坑 62）
    blk = W.read(sh, addr)              # 一次 COM 往返
    W.copy_values(src_sh, "B2:M31", sh, "S2:AD31")
    print(W.scan(sh, addr))             # {'####(列宽)': n, '#N/A': n}
    print(W.check(app))                 # 收尾体检，ok=True 才算干净

W.show(app, wb, sh, "A1:J20")           # 切表 + 选中，显性收尾
```

> 旧版这里写的是「项目内常驻模块 + 绝对路径」。v16 起模块随技能一起发（`scripts/wps_bulk.py`），通用、无业务词、无需外部路径，`import` 前只需把技能 `scripts` 目录加进 `sys.path`。

| 函数 | 作用 | 对应坑/规则 |
|---|---|---|
| `attach(progid, heal=True)` | 挂载已开 WPS 表格实例；探针读 `Workbooks.Item(1).Name` 失败时自动重建类型库缓存重挂 | 铁律 1（不 Dispatch）/ 坑 65 |
| `nm(s)` | 清 NBSP / 全角空格后去空白，用于名字比对 | 坑 30 |
| `book(app, kw)` / `sheet(wb, kw)` | 按关键字找簿 / 表 | 坑 38 / 43 / 55 |
| `read(sh, addr)` / `write(sh, addr, rows)` | 整块读回 / 整块写入；`write` 失败自动降级（整块→按行→按格，默认上限 200 格），返回 `'bulk'/'row'/'cell'` | 坑 5 / 26 / 44 / **66** |
| `write_formula(sh, addr, fs)` | 整块写公式 | 坑 11 |
| `copy_values(src_sh, src, dst_sh, dst)` | 值粘贴 `-4163`，保留目标格式 | 坑 58 |
| `unmerge_write_merge(sh, addr, rows, merges)` | 拆合并 → 写值 → 恢复合并 | 标题行整块粘贴 |
| `bounded(sh, max_rows)` | `UsedRange` 截断，防整列 | 坑 62 |
| `scan(sh, addr=None)` | 整块扫 `#`，区分列宽与真错误；`addr=None` 自动 `bounded` | 坑 37 / 44 / 62 |
| `diff(a, b, tol)` | 两块 tuple 逐格比对（内存里） | 零差异验收 |
| `State(app)` | `with` 包住，备份**全部存在的** 5 开关 → 关弹窗 → 退出无条件还原（异常路径也还原，PPT 缺失属性自动跳过） | 强制规则 A / 坑 63 |
| `check(app)` | 收尾体检，返回 dict 含 `ok`；只检查实际存在的属性 | 强制规则 A |
| `assert_clean(app)` | 体检不过直接抛错，收尾必调 | 强制规则 A / 坑 63 |
| `unsaved_books(app)` | 列出所有 `Saved=False` 的簿，收尾清点用 | 坑 63 |
| `guard_saved(wb, allow_unsaved=False, on_unsaved="raise")` | `Saved=False` 时抛错（用户有未保存改动，先问）；`on_unsaved="warn"` 只告警不中断（照常写、不代存） | 坑 63 |
| `show(app, wb, sh, addr, unhide=False)` | 切表 + 选中 + 清 `CutCopyMode`；先查隐藏行列，命中打印告警，返回 `(sheet名, 选区, 告警文本)`；`unhide=True` 临时取消隐藏（**不许 Save**） | 收尾展示 / 坑 67 |
| `hidden_axes(sh, addr)` | 返回 `(隐藏列字母列表, 隐藏行号列表)`，展示前必查 | 坑 67 |
| `databar_solid(sh, addr)` | 数据条改实心（WPS：`0`=实心）+ `AxisPosition=2` 去中轴，返回命中个数 | 坑 64 |
| `export_png(sh, addr, path)` | 区域导 PNG 肉眼核验（`CopyPicture` + `Chart.Export`，临时图表 `finally` 删除） | 坑 64 |
| `Timer()` | `with` 计时，`.sec` 取秒 | 性能自查 |

**关键点**：模块里每个对外函数只做一次 Range 级 COM 调用，逐格循环在结构上写不出来——"记得坑 44"就不需要了，默认路径本身就是对的。

## 4. 运行前必过静态检查：`scripts/lint_com.py`

再好的模块也拦不住「绕过模块自己写」。所以在跑脚本之前加一道自动关卡：

```
python scripts/lint_com.py 你的脚本.py        # 命中返回 1，并打印改法
python scripts/lint_com.py scripts/*.py       # 批量
```

用 AST 静态扫描，不连 WPS、不执行任何操作、零副作用。判定规则：

| 规则 | 命中 | 后果 |
|---|---|---|
| R1 | `for` 循环内出现 `Cells(...)` | 逐格读写（坑 5 / 11 / 44） |
| R2 | 循环内 `Rows(i).Delete()` / `Insert()` | 逐行增删（坑 15 / 51） |
| R5 | 循环内读 `.Text` / `.Formula` | 逐格取值（坑 11 / 37） |
| R4 | 全文 `Cells(` >8 次且无整块 `Range` | 疑似逐格拼装 |
| **R6** | 裸写 app 开关（`bak = app.X` / `app.X =` / `setattr(app,`）**且全文无 `State(`** | **硬失败**，改用 `with State(app):`（坑 63） |
| **R7** | 有 `wb.Save()` / `SaveAs`，但全文无 `check(` / `assert_clean(` | **硬失败**，保存前后必须体检 + 先判 `wb.Saved`（坑 63） |

**R6 / R7 不给豁免**（`# noqa:cells` 只对 R1~R5 生效），出现就是写法不对。

确有必要逐格（<20 格）时，在该行末尾加 `# noqa:cells` 显式豁免，并在汇报里说明格数——**豁免要留痕，别图省事**。

这条关卡的意义：把「记得别逐格」从**自觉**变成**可验证**。AI 自己跑一遍就知道有没有犯，用户也能一眼看到检查结果。
