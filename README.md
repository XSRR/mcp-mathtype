# mcp-mathtype

在 Windows 上，把 DOCX 正文中的 `[[EQ_001]]` 替换为**可以双击编辑的 MathType 公式**。输入是 LaTeX，输出是一份新的 Word 文档，原稿保持不变。

**0.2.0** 新增 `mathtype_insert_at_marker`。它在 Microsoft Word 中粘贴原生 `Equation.DSMT4` 对象，保存后关闭并重开副本，再双击目标公式进入 MathType，核对回读结果。找不到唯一标记或验收失败时，不发布目标文件。

适合先用 WPS 或 Word 写正文、再由 Codex 填公式的流程。服务独立运行，WPS MCP 是可选的。

## 先看一个例子

在 `D:\Papers\draft.docx` 中写入下面两段，保存并关闭文档。

> 由勾股定理 [[EQ_001]] 可得斜边长度。
>
> 联立方程如下。
>
> [[EQ_002]]

让 Codex 调用 `mathtype_insert_at_marker`，先插入行内公式。

```json
{
  "input_docx": "D:\\Papers\\draft.docx",
  "output_docx": "D:\\Papers\\step-1.docx",
  "marker": "[[EQ_001]]",
  "latex": "a^2+b^2=c^2"
}
```

等待第一步返回 `success: true`，再以上一步输出为输入，插入两行方程。

```json
{
  "input_docx": "D:\\Papers\\step-1.docx",
  "output_docx": "D:\\Papers\\final.docx",
  "marker": "[[EQ_002]]",
  "latex": "\\begin{array}{l}x+y=3\\\\x-y=1\\end{array}"
}
```

最终在 Word 中打开 `final.docx`，两个位置都应能双击进入 MathType。JSON 中需要转义反斜杠，直接输入 LaTeX 时第二个公式写作 `\begin{array}{l}x+y=3\\x-y=1\end{array}`。

## 运行条件

- **Windows 交互式桌面**，可运行 Windows PowerShell 和本地脚本。执行期间请保持桌面解锁，让 Word 和 MathType 窗口处于可见状态。
- **Microsoft Word 桌面版**，首次启动设置已完成，能够编辑并保存 DOCX。即使 WPS 接管了 `Word.Application`，主工具也会从 Windows 的 Word 安装注册项定位 `WINWORD.EXE` 并核对进程。
- **MathType 桌面版**，支持粘贴 LaTeX、复制 OLE 和 MathML，并已注册 `Equation.DSMT4`。已在 MathType 6.9a 上验证上述两个公式，其他版本的窗口类和剪贴板格式可能不同。
- **Python 3.10+**，建议使用 64 位 Python 3.11 或更高版本。源码运行无需额外安装 Python 包。自动写入 Codex 注册项需要 Python 3.11+。

只处理可信的本地文档。自动化会使用前台键盘、鼠标和系统剪贴板。请先保存重要的剪贴板内容，运行时避免切换窗口、移动鼠标或复制粘贴。程序会尝试恢复之前的文本，无法保证恢复图片、文件等其他剪贴板数据。

## 接入 Codex

在希望长期保留项目的位置打开 PowerShell。

```powershell
git clone https://github.com/XSRR/mcp-mathtype.git
cd mcp-mathtype
python .\scripts\smoke_mcp.py
python .\scripts\register_global.py
```

第一条 Python 命令测试 JSONL 通信，不启动 Office。第二条只打印配置预览，使用当前 Python 和项目的绝对路径。确认后执行以下命令注册到当前用户的 Codex。

```powershell
python .\scripts\register_global.py --apply
codex mcp get mathtype
```

脚本默认使用 `~/.codex/config.toml`，设置了 `CODEX_HOME` 时使用该目录。如果已有 `[mcp_servers.mathtype]`，脚本会保留原项。升级旧版、移动目录或使用 Python 3.10 时，可用预览内容手动更新该节，避免重复注册。重新打开 Codex 会话后检查工具列表。

**自定义安装路径。** 程序优先使用 `MATHTYPE_EXE`，随后检查 `Equation.DSMT4` 的注册路径和常见安装目录。自动识别失败时，在首次注册前指定路径。

```powershell
python .\scripts\register_global.py --mathtype-exe 'D:\Apps\MathType\MathType.exe' --apply
```

已有注册项时，在配置中添加或更新对应环境变量。

```toml
[mcp_servers.mathtype.env]
MATHTYPE_EXE = 'D:\Apps\MathType\MathType.exe'
```

其他支持 stdio 的 MCP 客户端可用 Python 启动 `src/mcp_mathtype/server_jsonl.py`。已安装 Python 包时也可以运行 `mcp-mathtype` 命令。建议将工具调用超时设为 300 秒。

## 主工具的输入与验收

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

**验证边界。** 工具对简单代数、部分数学结构和单列数组做额外检查。回读一致说明公式在保存前后保持一致，无法证明 MathType 正确解释了任意复杂 LaTeX。重要公式仍应对照原式复核。

## 排错

| 阶段 | 建议 |
| --- | --- |
| `validate`、`source_lock` | 检查绝对路径、文件占用和写入权限。为输出选择未使用的文件名。 |
| `marker_count`、`word_find` | 确认标记只出现一次，位于普通正文且不跨段。 |
| `word_start`、`word_open` | 手动确认 Word 能正常编辑文档，处理许可弹窗，检查保护状态和修订模式。 |
| `clipboard_lock`、`mathtype_copy` | 等待其他公式操作结束。确认 MathType 能导入 LaTeX 并复制原生对象。 |
| `word_verify`、`word_reopen`、`double_click`、`mathtype_readback` | 检查 Office 弹窗、桌面遮挡、显示缩放和 OLE 关联。不要把残留的 `.mt-*` 暂存文件当作成稿。 |

## 全部工具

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

## 开发与测试

在仓库根目录运行以下命令。

```powershell
$env:PYTHONPATH = "$PWD\src"
python -m unittest discover -s tests -v
python .\scripts\smoke_mcp.py
```

自动测试覆盖标记缺失、重复、跨文本片段、已有对象误判、输出冲突、原稿保护和剪贴板互斥等情况。实际桌面验收请使用开头的两步示例，再准备一份含两个相同标记的文档，确认工具报告 `marker_count` 且不产生输出文件。
