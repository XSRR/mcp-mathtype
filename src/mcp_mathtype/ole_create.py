from __future__ import annotations

import json
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from .docx_inspect import inspect_docx
from .paths import DIAGNOSTICS


REAL_OLE_OUTPUT = DIAGNOSTICS / "mathtype_ole_real_test.docx"
DEFAULT_FORMULA = r"\frac{\sum_{i=1}^{n}(X_i-\mu)^2}{\sigma^2}\sim\chi^2(n)"


def _ps_string(value: str) -> str:
    return "'" + value.replace("'", "''") + "'"


def _ole_script(output_path: Path, formula: str) -> str:
    # The formula is intentionally kept in this UTF-8 script file, not passed
    # through a PowerShell pipeline. Current implementation tests OLE creation
    # first; MathType LaTeX import is marked failed unless an automation path is
    # discovered later.
    return f"""
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$outputPath = {_ps_string(str(output_path))}
$formula = {_ps_string(formula)}
$result = [ordered]@{{
  mathtype_process_seen_before = $false
  mathtype_process_seen_after = $false
  mathtype_started_or_seen = $false
  equation_dsmt4_created = $false
  latex_import_attempted = $false
  latex_import_success = $false
  latex_import_method = $null
  latex_import_errors = @()
  inserted_docx = $false
  host = $null
  failure_stage = $null
  errors = @()
}}

function Try-LatexImport {{
  param($Shape, [string]$Formula)
  $script:result.latex_import_attempted = $true
  $oleObject = $null
  try {{
    $oleObject = $Shape.OLEFormat.Object
  }} catch {{
    $script:result.latex_import_errors += ('OLEFormat.Object unavailable: ' + $_.Exception.Message)
    return
  }}
  if ($null -eq $oleObject) {{
    $script:result.latex_import_errors += 'OLEFormat.Object returned null'
    return
  }}

  foreach ($propertyName in @('LaTeX', 'Latex', 'TeX', 'Tex', 'Equation')) {{
    try {{
      $oleObject.$propertyName = $Formula
      $script:result.latex_import_success = $true
      $script:result.latex_import_method = ('property:' + $propertyName)
      return
    }} catch {{
      $script:result.latex_import_errors += ('property ' + $propertyName + ': ' + $_.Exception.Message)
    }}
  }}

  $bindingFlags = [System.Reflection.BindingFlags]'InvokeMethod'
  foreach ($methodName in @('SetLaTeX', 'SetLatex', 'SetTeX', 'SetTex', 'SetEquation', 'ImportLaTeX', 'ImportLatex')) {{
    try {{
      $oleObject.GetType().InvokeMember($methodName, $bindingFlags, $null, $oleObject, @($Formula)) | Out-Null
      $script:result.latex_import_success = $true
      $script:result.latex_import_method = ('method:' + $methodName)
      return
    }} catch {{
      $script:result.latex_import_errors += ('method ' + $methodName + ': ' + $_.Exception.Message)
    }}
  }}
}}

function Seen-MathType {{
  $p = Get-Process -Name 'MathType' -ErrorAction SilentlyContinue
  return [bool]$p
}}

function New-Ole-WithWord {{
  param([string]$Path)
  $word = $null
  $doc = $null
  try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $doc = $word.Documents.Add()
    $selection = $word.Selection
    $selection.TypeText('MathType OLE real test')
    $selection.TypeParagraph()
    $shape = $selection.InlineShapes.AddOLEObject('Equation.DSMT4', '', $false, $false)
    if ($null -ne $shape) {{
      $script:result.equation_dsmt4_created = $true
      Try-LatexImport -Shape $shape -Formula $formula
    }}
    $selection.TypeParagraph()
    $selection.TypeText('Implementation path: empty Equation.DSMT4 OLE object inserted. LaTeX import was not completed.')
    $doc.SaveAs2($Path, 16)
    $script:result.inserted_docx = Test-Path -LiteralPath $Path
    $script:result.host = 'Word'
  }} finally {{
    if ($null -ne $doc) {{ $doc.Close($false) | Out-Null }}
    if ($null -ne $word) {{ $word.Quit() | Out-Null }}
  }}
}}

function New-Ole-WithWps {{
  param([string]$Path)
  $wps = $null
  $doc = $null
  try {{
    $wps = New-Object -ComObject KWPS.Application
    $wps.Visible = $false
    $doc = $wps.Documents.Add()
    $selection = $wps.Selection
    $selection.TypeText('MathType OLE real test')
    $selection.TypeParagraph()
    $shape = $selection.InlineShapes.AddOLEObject('Equation.DSMT4', '', $false, $false)
    if ($null -ne $shape) {{
      $script:result.equation_dsmt4_created = $true
      Try-LatexImport -Shape $shape -Formula $formula
    }}
    $selection.TypeParagraph()
    $selection.TypeText('Implementation path: empty Equation.DSMT4 OLE object inserted. LaTeX import was not completed.')
    $doc.SaveAs($Path) | Out-Null
    $script:result.inserted_docx = Test-Path -LiteralPath $Path
    $script:result.host = 'WPS Writer'
  }} finally {{
    if ($null -ne $doc) {{ $doc.Close($false) | Out-Null }}
    if ($null -ne $wps) {{ $wps.Quit() | Out-Null }}
  }}
}}

$result.mathtype_process_seen_before = Seen-MathType
New-Item -ItemType Directory -Path (Split-Path -Parent $outputPath) -Force | Out-Null
if (Test-Path -LiteralPath $outputPath) {{
  Remove-Item -LiteralPath $outputPath -Force
}}

try {{
  try {{
    New-Ole-WithWord -Path $outputPath
  }} catch {{
    $result.errors += ('Word failed: ' + $_.Exception.Message)
    $result.failure_stage = 'Word insertion failed'
    New-Ole-WithWps -Path $outputPath
  }}
}} catch {{
  $result.errors += ('WPS failed: ' + $_.Exception.Message)
  if (-not $result.failure_stage) {{
    $result.failure_stage = 'OLE object creation failed'
  }}
}}

$result.mathtype_process_seen_after = Seen-MathType
$result.mathtype_started_or_seen = [bool]($result.mathtype_process_seen_before -or $result.mathtype_process_seen_after -or $result.equation_dsmt4_created)
if ($result.equation_dsmt4_created -and $result.inserted_docx) {{
  $result.failure_stage = 'LaTeX import failed or unsupported by this automation path'
}}

$result | ConvertTo-Json -Depth 6
"""


def create_ole_test(
    output_path: str | Path = REAL_OLE_OUTPUT,
    formula: str = DEFAULT_FORMULA,
    timeout_sec: int = 90,
) -> dict[str, Any]:
    output = Path(output_path)
    script_text = _ole_script(output, formula)
    with tempfile.TemporaryDirectory(prefix="mcp_mathtype_ole_") as tmp:
        script = Path(tmp) / "create_ole.ps1"
        script.write_text(script_text, encoding="utf-8-sig")
        completed = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(script),
            ],
            text=True,
            capture_output=True,
            timeout=timeout_sec,
        )

    payload: dict[str, Any]
    try:
        payload = json.loads(completed.stdout) if completed.stdout.strip() else {}
    except json.JSONDecodeError:
        payload = {"raw_stdout": completed.stdout}
    payload["returncode"] = completed.returncode
    payload["stderr"] = completed.stderr.strip()
    payload["output_path"] = str(output)
    payload["inspection"] = inspect_docx(output)
    payload["mathtype_ole_created"] = bool(payload["inspection"].get("math_type_ole"))
    payload["empty_mathtype_ole"] = bool(
        payload["inspection"].get("math_type_ole") and not payload.get("latex_import_success")
    )
    payload["formula_double_click_edit_expected"] = bool(payload["inspection"].get("math_type_ole"))
    return payload
