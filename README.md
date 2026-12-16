# mcp-mathtype

让 Codex 在 Windows 上撰写 DOCX，并把 LaTeX 公式放到正文指定位置。用 Microsoft Word 打开成稿，**双击公式即可进入 MathType 编辑**。主工具在副本中操作，保留原稿。

[安装 MCP 与 Skill](#setup) · [两条公式的完整示例](#example) · [验收与排错](#verify) · [复制给 AI 的提示词](#prompts)

## 0.2.1 修复了什么

- **简单代数式进入数学模式。** 直接传 `T=aU+b`，主工具会把 `$T=aU+b$` 送入 MathType。已有成对定界符时不会再套一层。带反斜杠的 LaTeX 命令和多行数组保留原写法。
- **检测文本误转换。** 在粘贴前和双击回读后检查 MathML。整条式子只有 `mtext` 时停止。对简单代数式还检查变量、运算符和各行内容，避免把整条等式当作一个文字节点。
- **处理窗口失焦。** 工具会核对目标窗口，尝试激活它。必要时短暂将目标置前，确认命中标题栏后单击并撤销临时置顶。重开副本后，先关闭本次的临时编辑器，再重新定位公式。首次双击等待 12 秒仍无编辑器时，仅在 Word 保持前台、文档和目标对象未变且没有新编辑器的情况下重试一次双击。整个过程只粘贴一次。

**升级提示**　更新时请同步 Python 源码、`marker_word.ps1` 和全局 Skill，再重新连接 MathType MCP 或新建会话。已运行的服务可能仍使用旧代码。若返回 `Reconnect the server`，先重连，再核对输出路径。无需重复注册同一路径。

## Skill 和 MCP 怎么配合

| 组件 | 负责什么 |
| --- | --- |
| [Codex Skill](skills/wps-mathtype-workflow/SKILL.md) | 指导 Codex 判断哪些内容需要公式、生成 LaTeX、安排占位符、逐式调用工具并验收整稿。 |
| [MathType MCP 0.2.1](src/mcp_mathtype/server_jsonl.py) | 执行 `mathtype_insert_at_marker`，在桌面 MathType 中转换公式，粘贴到 Word 副本，保存重开后双击回读。 |
| [只读检查脚本](skills/wps-mathtype-workflow/scripts/check_docx.py) | 插入前查重，插入后对照最初的工作稿核对正文、公式位置与原生 OLE 数据。 |

**无需安装 WPS MCP。** Skill 沿用名称 `wps-mathtype-workflow`，Codex 可以直接生成 DOCX，也可以使用你指定的编辑器。只有明确要求使用 WPS MCP 时才调用它。

- **从零写报告**时，Codex 边写边记录公式和位置，等工作稿保存并关闭后，再按顺序插入。它不会在后台监听键盘或实时监视 WPS。
- **已经有 DOCX 和 LaTeX** 时，可直接给出标记与公式的对应关系，跳过正文写作。
- **只改文字或保留已有公式**时，跳过公式流程，不启动 MathType。若只想自行调用 MCP，可以不安装 Skill。

<a id="setup"></a>
## 安装 MCP 与 Skill

### 1. 准备环境

插入公式需要 Windows 交互式桌面、Windows PowerShell、能编辑和保存 DOCX 的 Microsoft Word 桌面版，以及能粘贴 LaTeX、复制 OLE 和 MathML 的 MathType 桌面版。先手动完成 Office 首次设置。主工具通过 `WINWORD.EXE` 启动 Word，并核对实际进程。

以下命令使用 Git、Codex CLI 和 Python 3.11+。源码运行只需 Python 标准库。Python 3.10 可运行服务，但需要手动添加注册项。

> [!IMPORTANT]
> 只处理可信文档。插入公式时会用到前台窗口、鼠标、键盘和剪贴板。请保持桌面解锁，避免切换窗口或复制粘贴。程序会尝试恢复剪贴板文本，其他格式可能丢失。

### 2. 注册 MathType MCP

在希望长期保留仓库的位置打开 PowerShell。已有本仓库的用户可在更新后的仓库根目录直接运行两条 Python 命令。

```powershell
git clone https://github.com/XSRR/mcp-mathtype.git
Set-Location .\mcp-mathtype
python .\scripts\smoke_mcp.py
python .\scripts\register_global.py
```

第一条 Python 命令检查 JSONL 通信和工具列表，不打开 Word。第二条打印配置预览。确认解释器和脚本路径正确后，再写入当前用户的 Codex 配置。

```powershell
python .\scripts\register_global.py --apply
codex mcp get mathtype
```

确认 `enabled` 为 `true`，启动参数指向 `src\mcp_mathtype\server_jsonl.py`。注册脚本使用绝对路径，请保留仓库目录。

<details>
<summary>已有旧注册、使用 Python 3.10、MathType 安装在自定义目录，或使用其他客户端</summary>

配置默认位于 `~/.codex/config.toml`。设置了 `CODEX_HOME` 时使用该目录下的 `config.toml`。若已有 `[mcp_servers.mathtype]`，注册脚本会保留原项。升级旧入口、移动目录或使用 Python 3.10 时，请根据预览核对并手动更新这一节，避免重复注册。

程序先读取 `MATHTYPE_EXE`，再尝试 `Equation.DSMT4` 的注册路径和常见安装目录。若自动识别失败，在现有配置中添加或更新以下环境变量，将路径换成实际值。

```toml
[mcp_servers.mathtype.env]
MATHTYPE_EXE = 'D:\Apps\MathType\MathType.exe'
```

首次注册也可以使用 `python .\scripts\register_global.py --mathtype-exe 'D:\Apps\MathType\MathType.exe' --apply`。

其他支持 stdio 的 MCP 客户端可用 Python 启动 `src/mcp_mathtype/server_jsonl.py`。已安装 Python 包时可运行 `mcp-mathtype`。建议将工具调用超时设为 300 秒。若客户端无法加载 Codex Skill，可以参考文末的通用提示词。

</details>

### 3. 为当前用户安装 Skill

MCP 注册和 Skill 安装是两个独立步骤。在仓库根目录继续执行下面的命令。它会复制整个 Skill 目录，已有同名目录时保留原文件。

```powershell
$codexRoot = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
$skillsDir = Join-Path $codexRoot 'skills'
$target = Join-Path $skillsDir 'wps-mathtype-workflow'
$source = (Resolve-Path -LiteralPath '.\skills\wps-mathtype-workflow' -ErrorAction Stop).Path

if (Test-Path -LiteralPath $target) {
    Write-Host "已存在，保留原目录，请先比较版本：$target"
} else {
    New-Item -ItemType Directory -Path $skillsDir -Force | Out-Null
    Copy-Item -LiteralPath $source -Destination $target -Recurse -ErrorAction Stop
}
Get-Item -LiteralPath "$target\SKILL.md", "$target\agents\openai.yaml", "$target\scripts\check_docx.py"
```

更新仓库后，已复制的 Skill 不会自动同步。请先比较仓库中的 `skills/wps-mathtype-workflow` 和已安装目录，保留自己的修改，再同步所需文件。

### 4. 在新会话中试用

新建 Codex 会话，在任意工作目录输入 `$wps-mathtype-workflow`。显示名称为“DOCX 写作与按需插入 MathType 公式”。Codex 也可以按任务描述自动选用它。希望明确指定工作流时，请保留提示词开头的 `$` 标识。

可以先发一条只读检查请求。

```text
$wps-mathtype-workflow
只检查环境。确认你能读取这个 Skill，能找到 mathtype_insert_at_marker 和
mathtype_inspect_docx_object_type，并能定位 Skill 自带的 check_docx.py。
不要创建文档、启动 Office 或修改配置。列出缺失项和实际核对过的内容。
```

<a id="example"></a>
## 两条公式的完整示例

下面展示一次对话背后的工具调用。使用 Skill 时可以直接复制[文末提示词](#prompts)，无需手写 JSON。

假设 `D:\Papers` 已存在，`draft.docx` 已保存并关闭，正文包含三个段落。

> 设温度与电压满足 [[EQ_001]]，其中 a 为斜率，b 为截距。
>
> 代入两个标定点，得到以下方程组。
>
> [[EQ_002]]

**先预检所有标记。** 在仓库根目录执行以下命令。输出的 `markers_in_order` 应包含两个标记。相同公式出现两次也要使用两个不同标记。

```powershell
$check = '.\skills\wps-mathtype-workflow\scripts\check_docx.py'
python -B $check 'D:\Papers\draft.docx' '[[EQ_001]]' '[[EQ_002]]'
```

**第一步，插入行内公式。** 将下面的参数交给 `mathtype_insert_at_marker`。

```json
{
  "input_docx": "D:\\Papers\\draft.docx",
  "output_docx": "D:\\Papers\\step-1.docx",
  "marker": "[[EQ_001]]",
  "latex": "T=aU+b"
}
```

**第二步，插入两行方程。** 确认第一步成功并通过回读检查，再将 `step-1.docx` 作为输入。若再次使用 `draft.docx`，会丢失刚刚插入的第一条公式。

```json
{
  "input_docx": "D:\\Papers\\step-1.docx",
  "output_docx": "D:\\Papers\\final.docx",
  "marker": "[[EQ_002]]",
  "latex": "\\begin{array}{l}a+b=10\\\\4a+b=70\\end{array}"
}
```

**最后，对照最初的工作稿核验成稿。** 仍在同一个 PowerShell 窗口执行以下命令。

```powershell
python -B $check 'D:\Papers\draft.docx' '[[EQ_001]]' '[[EQ_002]]' --final 'D:\Papers\final.docx'
```

本例应返回 `verified_positions: 2`。检查脚本只读 DOCX 的内部结构，不启动 Word。它不能代替桌面双击或视觉排版检查。本例在 Windows 桌面 Word 与 MathType 6.9a 上通过重开和双击回读。测试包括用临时窗口抢走前台，再由 MCP 恢复 MathType 焦点。其他版本的窗口类和剪贴板格式可能不同。

<a id="verify"></a>
## 验收与排错

### 主工具的参数和检查项

四个参数均为必填字符串。

| 参数 | 要求 |
| --- | --- |
| `input_docx` | 已保存并关闭的 DOCX 绝对路径。请勿让 WPS 和 Word 同时写入同一文件。 |
| `output_docx` | 新的 DOCX 绝对路径。父目录必须已存在，目标文件必须不存在。 |
| `marker` | 正文中唯一的单行文本，区分大小写，最多 120 个字符。建议使用 `[[EQ_001]]` 这样的独立标记。 |
| `latex` | 一个非空的 LaTeX 表达式。每次调用处理一个标记，多条公式请串行调用。 |

1. 以只读方式锁定原稿，在 DOCX 正文和 Word 主文档范围内分别查找标记。页眉、页脚、文本框和跨段标记不属于支持范围。
2. 在输出目录创建暂存副本。通过新开的 MathType 编辑窗口生成公式，仅在标记范围内粘贴 OLE 对象。
3. 核对新增对象的数量、起止位置和类型，比较周围正文及相邻字符和段落格式。文档其他位置的旧公式不能作为成功依据。
4. 在 Word 中保存、关闭并重开副本，双击目标位置，比较编辑器回读的 MathML 和粘贴前的结果。复核 DOCX 内对应的嵌入关系及原生公式数据后，才将副本改名为目标文件。

成功时可检查 `output_docx`、`prog_id`、`reopened`、`double_click`、`context_verified` 和 `embedding`。失败时查看 `failed_stage` 和 `error`。Word 会为 OLE 保存显示预览，检查工具可能同时报告图像和 OLE。主工具不使用图片、OMML 或纯文本作为替代结果。

### 怎样读懂返回值

| 字段 | 本例中的预期结果 |
| --- | --- |
| `version` | `0.2.1`。没有此项时先确认正在运行的服务版本。 |
| `math_mode_added` | 裸式 `T=aU+b` 为 `true`，多行数组为 `false`。此项只表示是否补了定界符。 |
| `mathml_verified` | 成功时为 `true`。检查 `mathml` 中的 `mi`、`mo` 和 `mn`，方程组应有两行 `mtr`。 |
| `focus` | 按顺序记录输入、Word 定位、编辑器回读时的前台状态。`already` 表示已在前台，`foreground` 表示激活成功，`caption` 表示进入标题栏恢复流程。 |
| `click_attempts` | 双击尝试次数，最多两次。它与插入对象的数量无关。 |

**验证边界。** 工具对简单代数、部分数学结构和单列数组做额外检查。回读一致说明公式在保存前后保持一致，无法证明 MathType 正确解释了任意复杂 LaTeX。重要公式仍应对照原式复核。

### 按失败阶段排查

| 阶段 | 建议 |
| --- | --- |
| `validate`、`source_lock` | 检查绝对路径、文件占用和写入权限。为输出选择未使用的文件名。 |
| `marker_count`、`word_find` | 确认标记只出现一次，位于普通正文且不跨段。 |
| `word_start`、`word_open` | 手动确认 Word 能正常编辑文档，处理许可弹窗，检查保护状态和修订模式。 |
| `clipboard_lock`、`mathtype_copy` | 等待其他公式操作结束。确认 MathType 能导入 LaTeX 并复制原生对象。 |
| `mathtype_input`、`word_focus` | 确认桌面已解锁、目标窗口没有被模态对话框阻塞。不要用额外的脚本发送按键或盲点窗口。 |
| `mathml_validate` | 核对单条源式、运算符和分行。整式是文本时不要交付，留意 MathType 的 LaTeX 导入支持。 |
| `word_verify`、`word_reopen`、`double_click`、`mathtype_readback` | 检查 Office 弹窗、桌面遮挡、显示缩放和 OLE 关联。不要把残留的 `.mt-*` 暂存文件当作成稿。 |

### 全部工具

| 工具 | 用途 |
| --- | --- |
| `mathtype_insert_at_marker` | 按唯一标记插入公式并执行重开、双击和位置核验。正式处理文稿时优先使用。 |
| `mathtype_probe` | 只读检查注册表和安装痕迹，不会验证实际编辑能力。 |
| `mathtype_inspect_docx_object_type` | 检查整份 DOCX 中的 OLE、OMML、图像及文本类型。 |
| `mathtype_batch_replace_placeholders_in_docx` | 旧版批处理，复用 Word 和 MathType 窗口。 |
| `mathtype_ui_paste_latex_to_docx` | 诊断桌面粘贴流程。 |
| `mathtype_create_ole_test` | 诊断 OLE 创建能力。 |
| `mathtype_latex_to_docx_test` | 早期转换诊断，可能只生成说明文档。 |

旧版批处理和诊断接口不具备主工具的全部保护措施。批处理可能复用已打开的 MathType 编辑窗口，请先保存当前工作，并仅用测试副本。诊断输出默认放在系统临时目录下的 `mcp-mathtype` 子目录。

### 开发与测试

在仓库根目录运行以下命令。

```powershell
$env:PYTHONPATH = "$PWD\src"
python -m unittest discover -s tests -v
python .\scripts\smoke_mcp.py
```

自动测试覆盖失焦恢复、遮挡拒点、错误窗口、定界符、纯文本误转换、标记缺失、重复、跨文本片段、已有对象误判、输出冲突、原稿保护和剪贴板互斥等情况。实际桌面验收请使用上面的两步示例，再准备一份含两个相同标记的文档，确认工具报告 `marker_count` 且不产生输出文件。

<a id="prompts"></a>
## 复制给 AI 的提示词

将示例路径、主题和数据来源换成你的实际内容。以下代码块是发给 AI 的自然语言，LaTeX 按原式书写，无需像 JSON 那样再次转义。

### A. 首次试用，生成包含两个公式的测试文档

```text
$wps-mathtype-workflow
请在当前工作目录新建一份温度传感器两点标定测试 DOCX。
第一段写出温度随电压变化的关系，行内式直接传 T=aU+b，不手动加美元符号。
第二段写明 1 V 对应 10 ℃，4 V 对应 70 ℃，再单独居中排出两行方程组
\begin{array}{l}a+b=10\\4a+b=70\end{array}

直接生成正文，不调用 WPS MCP。保留工作稿，按顺序用 MathType MCP
插入两个可编辑对象。关闭并重开副本，核对两个位置的双击回读。
检查行内式有独立的变量和运算符，方程组有两行。整式只有 mtext 时停止交付。
核对正文和残留标记，报告成稿路径、version、focus、click_attempts 和验收结果。
如果只完成部分步骤，请明确说明，不要把中间文件当作成稿。
```

### B. 按模板写论文或实验报告

```text
$wps-mathtype-workflow
请使用我提供的模板和实验记录，撰写《串联 RLC 电路的频率响应》实验报告。
保留封面、标题层级、页眉页脚及编号规则。区分理论推导与实测数据，
缺少的数据标为待补，不要编造测量结果。

自行判断阻抗、谐振频率和品质因数等表达式的排版方式，生成 LaTeX。
普通单位和简单数值保留为正文。独立公式居中，编号和标点放在对象外。
正文写完后仅对需要专业排版的公式调用 MathType MCP。
逐式核对上下标、分式和单位，再检查编号、分页与公式是否被裁切。
交付新的 DOCX，保留原模板和实验记录，列出尚需人工复核的内容。
```

### C. 为已有 DOCX 补公式，不改其他内容

```text
$wps-mathtype-workflow
输入文件是 D:\Papers\draft.docx，目标文件是 D:\Papers\final.docx。
只替换下面两个正文标记，不改写其他段落，不改变已有公式、样式和编号。

[[EQ_001]] 对应 a^2+b^2=c^2
[[EQ_002]] 对应 \begin{array}{l}x+y=3\\x-y=1\end{array}

先只读检查两个标记各出现一次。缺失、重复或目标文件已存在时停止并报告。
每次只插入一条，第二次以上次通过验收的副本为输入。
完成后用初始工作稿和最终副本做整体对照，报告两个对象的位置和回读结果。
```

### D. 仅润色，保留已有公式

```text
请在副本中润色我上传的 DOCX，只处理正文语句。
保持所有已有公式、编号、图表、引用及排版，不新增或转换公式。
无需启动 MathType 或 WPS MCP。请用能保留原有嵌入对象的方式处理，
核对修改前后的公式对象是否完整，并报告无法确认的内容。
```

### E. 其他 AI 客户端已连接 MCP，但无法加载 Skill

```text
请处理我指定的 DOCX 和公式清单。先检查你能否调用 mathtype_insert_at_marker。
若无法调用，请报告缺失的工具，不要声称已完成插入。

只在工作副本中编辑。为每个待插入的公式保留唯一正文标记，检查所有标记后
保存并关闭文件。依次调用 mathtype_insert_at_marker，传入 input_docx、
output_docx、marker 和 latex。每轮使用新的输出路径，成功后再处理下一条。

逐次确认 success、reopened、double_click、context_verified、mathml_verified 均为 true，
prog_id 为 Equation.DSMT4，inline_after 等于 inline_before 加一。
将返回的 mathml 与源式核对。最后检查所有计划位置、周围文字和公式编号。
不要用图片、OMML 或纯文本替代。若失败，保留原稿和最后通过的副本，
报告具体标记、failed_stage 和 error。未验证双击编辑时标注“未完成验收”。
```
