# mcp-mathtype

独立 MathType MCP 项目。它不依赖 `mcp-wps`，也不修改 WPS Writer、Presentation 或 Spreadsheet 自动化逻辑。

## 启动

```powershell
python C:\Users\HP\Documents\Codex\mcp-mathtype\src\mcp_mathtype\server.py
```

## 工具

- `mathtype_probe`: 只读检测本机 MathType / Design Science / WIRIS / OLE / COM / DLL / 插件迹象。
- `mathtype_latex_to_docx_test`: 尝试通过 MathType 路径生成 DOCX 测试文件。没有可自动化调用的 MathType OLE/COM/API 时，只生成说明文档，不冒充 MathType 公式对象。
- `mathtype_inspect_docx_object_type`: 检查 DOCX 中是否存在 MathType OLE、OMML、图片、纯文本公式或未知对象。

## 默认测试输出

```text
D:\Users\桌面\电子系统集成\mathtype_bridge_test.docx
```

默认不导出 PDF，不生成 PNG。
