# wps-live-edit

> 让 AI 挂载你**正在用**的 WPS：不关源文件、不打断手头工作、像人一样一步步改 Word / Excel / PPT。

`Windows` · `WPS Office`（兼容 MS Word/Excel/PowerPoint）· `pywin32` · `Agent Skill`

---

## 为什么写这个

想必有许多朋友和我一样，工作中主要用 WPS，尤其经常用 WPS 表格处理数据。把这类活交给 AI 时，常见的情况是：

- AI 往往**重新造一个新文件**出来，或者要求你**必须关闭源文件**才能修改；
- 你**看不到 AI 正在改什么、改到哪一步了**；
- 反复开关文件，对**老旧机子和超大文件**都十分不友好；
- 长流程里没办法让 AI **主动停下来，让人接管**。

这个 skill 就是从近期的实际工作里一点点踩坑整理出来的：让 AI 修改 Word / Excel / PPT 时**不关闭源文件、不打断你的其他工作**，并且**像人一样**操作修改文档——可以像带实习生那样，让 AI 走一步、你看一步。

希望对你有帮助。**欢迎把你遇到的其他踩坑点提 issue**，实测验证后会合并进对应分册。

## 它是怎么工作的

- **挂载，不新建**：用 `GetActiveObject` 挂到你已经打开的 WPS 实例上，不另起进程、不另开副本、**绝不 `Quit()`、绝不关你的文档**；
- **只动目标文档**：写入后回读校验再 `Save()`，其余内容和格式原样保留；
- **两种操作模式**，执行前会先问你用哪种：

| | 勿扰模式（后台静默） | 显性模式（看得见） |
|---|---|---|
| 焦点 | 不抢焦点、不碰你的选区 | 把目标窗口顶到前台 |
| 动作 | 直接对目标对象读写 | 像人一样：激活工作簿 → 激活 sheet → 选中目标区域 → 写入 |
| 适用 | 你还要用电脑干别的 | 调试 / 演示，你要盯着它操作 |

- **善后强制还原**：`DisplayAlerts`、`ScreenUpdating`、`Calculation` 等 app 级开关先备份、后修改、`finally` 恢复，结束还有一次状态体检，不会把你的 WPS 改得"不受控制"。

## 防止「又写逐格代码」（v16 新增的三层机制）

坑库里写满"禁止逐格读写"没用——AI 不读 references/ 就看不到，照样写 `for r in range(...): sh.Cells(r,c).Value = ...`，20 万格跑 3~5 分钟。所以 v16 把约束做成三层，越靠前越难绕过：

| 层 | 位置 | 作用 |
|---|---|---|
| 1 | `description` | 技能列表里 100% 被读到的文本，直接写明"必须整块 Range、禁止逐格、先跑 lint" |
| 2 | SKILL.md 顶部「⛔ 红线」+ 六条铁律第 1 条 | 加载技能必读区，8 条硬约束在最前面，不等读到标准流程 |
| 3 | `scripts/wps_bulk.py` + `scripts/lint_com.py` | **给现成函数，不给禁令**；再加一个静态检查器，跑一下就知道有没有逐格 |

关键认知：**禁令不如模板**。有 `W.read` / `W.write` 可抄，AI 就不会自己拼 `Cells` 循环；`lint_com.py` 用 AST 找 `for` 循环里的单格访问，命中返回非 0，是唯一能自动发现"又犯了"的关卡。

## 防止「规则被示例带歪」（v17 新增）

v16 把约束前置到了 description、红线、lint 三层，2026-11-10 又出事了——但这次不是没读到规则，是**规则和示例互相矛盾**：铁律写着「善后必须还原」，示例却写着不带 `try/finally` 的裸备份还原。执行脚本整段照抄示例，中途抛异常，还原那行永远执行不到，`DisplayAlerts` 挂在 `False` 两小时，用户关表格不再提示保存。

**执行者跟着代码走，不跟着规则条走。** 所以 v17 把示例本身改成不可绕过的写法：

| 改动 | 内容 |
|---|---|
| 开工卡 | SKILL.md 首屏三行：`attach()` → `with State(app):` → `assert_clean(app)`，抄完就合规 |
| 三节示例全改 | 文字 / 表格 / 演示的标准流程全部 `with W.State(app):` 包住，手写备份还原彻底删除 |
| 铁律第 6 条 | 善后改为「禁止手写」，手写即违规；动簿前先 `guard_saved` 读 `Saved` |
| lint R6 / R7 | R6：裸写 app 开关且全文无 `State(` → 判失败；R7：有 `Save` 却无 `check(` / `assert_clean(` → 判失败。硬失败，不给豁免 |
| 坑 63 | 记录「示例即规范」这条元规则，防止下次改技能又写出更短但不合规的示例 |

```python
import wps_bulk as W
app = W.attach()
with W.State(app):          # 进入备份全部存在的开关，退出无条件还原（异常路径也还原）
    W.guard_saved(wb)       # 用户有未保存改动时先问，不直接 Save
    ...
    wb.Save()
W.assert_clean(app)         # 不过就抛错，不许带着脏状态报完成
```

## 回读值对不上效果：v18 补的四件事

2026-11-11 / 11-13 两次现场，暴露的是同一类问题——**代码没写错、回读值也"对"，但用户看到的结果是反的、坏的、看不见的**：

| 坑 | 现象 | 处理 |
|---|---|---|
| 64 数据条 | 按 Excel 文档把 `BarFillType` 设成 1 以为变实心，界面反而变渐变，回读值还理直气壮等于 1 | WPS 里 **0=实心、1=渐变**，与文档相反；`AxisPosition=2` 才去掉中间那条轴。`W.databar_solid()` 一行搞定，`W.export_png()` 导图肉眼核验 |
| 65 类型缓存 | `attach()` 成功、`Windows.Count` 正常，但 `wb.Name` 全部 `AttributeError('Item.Name')` | `gen_py` 缓存损坏后退回 dynamic dispatch。`W.attach()` 探针失败会自动 `gencache.EnsureDispatch` 重建缓存重挂一次 |
| 66 写入形状 | `Range('E16:F16').Value = ((29, 0.3152),)` 抛 `DISP_E_EXCEPTION`，同一张表多行多列却一次成功 | WPS 对**单行多列**的形状推断不稳。`W.write()` 带降级链 整块→按行→按格，有格数上限，降级会告警并返回 `'row' / 'cell'` |
| 67 隐藏列 | 数据读对了、也 `Select` 了，用户说"你选中的是隐藏的列，我看不到" | COM 读值不分显示状态。`W.hidden_axes()` 先查、`W.show(..., unhide=True)` 临时取消隐藏（**不许 Save**），告警写进回复 |

一句话：**回读值只能证明"赋值成功"，证明不了"用户看到的效果"**——数据条要导图看，展示要先查隐藏状态。

## 使用案例

**例 1 · 显性模式（我看着你改）**

> 帮我把新数据贴到通报模板里，新数据我已经下载好并打开了。使用 wps-live-edit 技能，**显性模式**，我看着你操作；操作完先别保存，等我自己确认后再保存。

AI 会像人一样依次把目标工作簿顶到前台、激活对应 sheet、选中将改的区域再写入，每一步你都看得见；最后停在"未保存"状态等你确认。

**例 2 · 勿扰模式（别打扰我）**

> 把我框选出来的单元格按表头和列名信息补充完整，关键数据在 Sheet1 的 D–F 列。使用 wps-live-edit 技能，**勿扰模式**后台静默操作，别抢我的焦点，我还要干别的活。

AI 在后台直写目标区域，不 `Activate`、不碰你的选区；前后各采一次前台窗口标题自检，证明没打扰你。

## 踩坑库（这个 skill 的核心价值）

67 条全部来自真实使用中稳定复现的坑，其中不少是 WPS 特有行为，在 MS Office 的文档里根本查不到。随便举几个：

- **WPS 的 `Find.Execute(Replace=2)` 会假成功**：返回 `True`，但文档一个字都没改，且零报错（坑 1）；
- **PPT 里碰 `TextRange.ParagraphFormat` 会摧毁整页文本渲染**：文字不再换行、横向冲出页面，全程零报错、照样保存成功（坑 45，全局最高危红线）；
- **筛选 + `SpecialCells` 搬运会静默错位**：粘贴后整体下移 1 行、末尾溢出，而且 `Areas.Count` 完全看不出异常（坑 11 / 41）；
- **筛选后 `Selection.Delete` 删的是「可见行」**：筛「要留的」再删 = 把要留的删光，4 万多行删完撤不回来（坑 51，全局最高危）；
- **跨脚本粘贴静默贴空**：界面上虚线框还在，其实剪贴板早失效了（坑 40）；
- **数据条「实心」在 WPS 里是 0、不是 1**：按 Excel 文档设 1，界面反而变渐变（坑 64）；
- **选中隐藏列给用户看，等于什么都没做**：数据读对了、也 `Select` 了，用户屏幕上就是没有（坑 67）。

坑按组件分册，按需加载：

| 分册 | 覆盖 | 代表内容 |
|---|---|---|
| [references/pits-word.md](references/pits-word.md) | 坑 1~4 | Find 假成功、整段赋值污染格式 |
| [references/pits-sheet.md](references/pits-sheet.md) | 坑 5~67 | 批量读写、筛选搬运四硬限制、删可见行、RPC 重试、错误值扫描 |
| [references/pits-ppt.md](references/pits-ppt.md) | 坑 45~50 | ParagraphFormat 红线、纯净重建法、导 PNG 核验 |
| [references/api-matrix.md](references/api-matrix.md) | 速查 | ProgID 对照、三组件 API 对照、差异速查表 |
| [references/ops-workflow.md](references/ops-workflow.md) | 工程实践 | PowerShell 写脚本、体检/执行/校验三段分离、收尾切表展示、wps_bulk 函数表 |

## 安装

1. 环境要求：Windows + 已安装 WPS Office（装了 MS Office 也能用，ProgID 会自动降级），Python 3 且已装 `pywin32`：

   ```
   pip install pywin32
   ```

2. 把 `wps-live-edit/` 整个目录放进你的 agent 技能目录，例如 Claude Code（Windows）：

   ```
   %USERPROFILE%\.claude\skills\wps-live-edit
   ```

   其他支持 Agent Skill 规范的工具同理（目录结构见下）。

3. 使用时先在 WPS 里打开目标文档，然后直接对 AI 说你的需求，并指明用哪种模式（见上方案例）。

## 目录结构

```
wps-live-edit/
├── SKILL.md                # 主技能文件：顶部红线 / 何时用 / 双模式 / 六条铁律 / 强制规则 / 标准流程
├── references/             # 坑库与速查（按需加载）
│   ├── pits-word.md        # 坑 1~4（文字）
│   ├── pits-sheet.md       # 坑 5~67（表格）+ 建表经验
│   ├── pits-ppt.md         # 坑 45~50（演示）+ 纯净重建法
│   ├── api-matrix.md       # ProgID / API / 差异速查
│   └── ops-workflow.md     # 写脚本 / 三段分离 / 收尾展示
├── scripts/
│   ├── wps_bulk.py         # 表格批量读写模块（读写一律走它，结构上写不出逐格）
│   ├── lint_com.py         # 逐格读写静态检查器（AST，运行前必跑）
│   ├── wps_live.py         # 文字组件命令行封装（list / info / dump / find / replace）
│   └── wps_com_utils.py    # 表格公共函数库（重试、找簿、错误扫描、状态还原、筛选搬运）
├── icon.png
└── VERSION.txt
```

## 不适合的场景

- **无人值守的批量处理**——那种场景应该自己 `Dispatch` 开实例、做完 `Quit`，和本技能的路线正好相反；
- **目标文档根本没打开**——直接改文件更简单可靠，不必挂载。

## 贡献

遇到新的踩坑点欢迎提 issue，最好附上：WPS 版本号、最小复现代码、现象描述（有截图更好）。实测确认后会合并进对应分册并注明来源。PR 同样欢迎。

---
如果你也在让 AI 帮你干 WPS 的活，希望这个 skill 能让你少踩一遍我踩过的坑。
