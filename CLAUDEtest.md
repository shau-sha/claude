# CLAUDE working notes — Personal\Claude folder

Project-level instructions and reusable recipes for Claude sessions working in this folder. Captured from the 2026-05-24 session that formatted `Claude test excel.xlsx`.

---

## 1. Standing rule: ask before every edit

**Confirm with the user in chat before any write to a user-owned file.** No matter how small.

- Applies to: `.xlsx`, `.docx`, `.pptx`, source files, configs, anything the user owns.
- Plan-mode approval and tool-permission auto-allows do **not** count as standing consent — still ask in chat.
- Exempt: my own memory files and the plan file.
- One confirmation per logical edit is enough — don't re-ask for trivial sub-steps inside the same approved operation, but **do** re-ask when the user requests a new edit.
- Phrase the ask as a single short line: `OK to apply <change> to <file> now?` Use `AskUserQuestion` so the user can pick "Yes / Yes-but-to-a-copy / Hold off".

Why: user asked explicitly on 2026-05-24. Persistent feedback memory at `~/.claude/projects/.../memory/feedback_ask-permission-before-edits.md`.

---

## 2. Bain Excel formatting standard

Default styling for any tabular Excel output unless the user overrides.

| Element | Rule |
|---|---|
| **Header row** | Bold, font color `#CD0000` (Bain red), horizontally **centered** |
| **Text columns** | Left-aligned |
| **Numeric columns** | Right-aligned |
| **Money columns** (sales, revenue, price, cost, margin, $-denominated KPIs) | Number format `"$"#,##0.00` |
| **Non-money numerics** (volume, count, units, %, index, IDs) | Plain number format, **no `$`** |
| **Borders** | Thin black on all four sides of every cell in the table range |
| **Layout** | Drop metadata rows ("Last changed on:", "Sheet X" titles, row indices) from the table itself — the table is just headers + data |

Color reference: `#CD0000` = R 205, G 0, B 0. In Excel COM, `Font.Color = 205` (the Long is BGR-encoded so the red byte ends up as the low byte).

When in doubt: ask which columns are money (the "sales yes, volume no" rule) and whether to use 2 decimals (`$#,##0.00`) vs whole dollars (`$#,##0`) vs accounting format.

---

## 3. Recipe: format an `.xlsx` with PowerShell + Excel COM

Excel is installed on Bain Windows machines, so COM is the cleanest approach — it preserves printer settings, custom properties, theme colors, etc. that an openpyxl rewrite would lose.

### Template script

```powershell
$src = (Resolve-Path ".\<input>.xlsx").Path
$dst = Join-Path (Split-Path $src) "<input> - formatted.xlsx"
if (Test-Path -LiteralPath $dst) { Remove-Item -LiteralPath $dst -Force }

$excel = New-Object -ComObject Excel.Application
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open($src)
    $ws = $wb.Worksheets.Item(1)

    # 1. Clear anything outside the table (titles, indices, metadata)
    $ws.Range("B3:B8").Clear() | Out-Null

    # 2. Header row — bold, Bain red, centered
    $header = $ws.Range("C4:E4")
    $header.Font.Bold = $true
    $header.Font.Color = 205                # 0x0000CD (BGR for #CD0000)
    $header.HorizontalAlignment = -4108     # xlCenter

    # 3. Text columns — left
    $ws.Range("C5:D8").HorizontalAlignment = -4131  # xlLeft

    # 4. Money column — right + $ format
    $sales = $ws.Range("E5:E8")
    $sales.HorizontalAlignment = -4152      # xlRight
    $sales.NumberFormat = '"$"#,##0.00'

    # 5. Thin black borders around the whole table
    $table = $ws.Range("C4:E8")
    foreach ($edge in 7,8,9,10,11,12) {     # xlEdgeLeft/Top/Bottom/Right + xlInsideVertical/Horizontal
        $b = $table.Borders.Item($edge)
        $b.LineStyle = 1                    # xlContinuous
        $b.Weight = 2                       # xlThin
        $b.Color = 0                        # black
    }

    $wb.SaveAs($dst, 51)                    # 51 = xlOpenXMLWorkbook (.xlsx)
    $wb.Close($false)
    Write-Host "Saved: $dst"
} catch {
    Write-Host "ERROR: $_"
    throw
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
```

### Excel COM constants worth remembering

| Constant | Value | Meaning |
|---|---|---|
| `xlCenter` | `-4108` | HorizontalAlignment center |
| `xlLeft` | `-4131` | HorizontalAlignment left |
| `xlRight` | `-4152` | HorizontalAlignment right |
| `xlContinuous` | `1` | Border line style |
| `xlThin` | `2` | Border weight |
| `xlEdgeLeft/Top/Bottom/Right` | `7/8/9/10` | Outer borders |
| `xlInsideVertical/Horizontal` | `11/12` | Inner gridlines |
| `xlOpenXMLWorkbook` | `51` | `.xlsx` SaveAs FileFormat |

### Gotchas

- **File must be closed in Excel** before COM opens it — otherwise `SaveAs` fails with a lock error.
- **`Font.Color` is BGR-encoded** as a Long, not RGB. `#CD0000` → `205` (or `0x0000CD`), not `13434880`.
- **Save to a copy by default** (`<name> - formatted.xlsx`) unless the user explicitly says overwrite — protects the original.
- **Always `try/finally` and `Quit()` + release the COM object**, otherwise `EXCEL.EXE` lingers in Task Manager.
- **`HorizontalAlignment = -4131`** sets explicit left; the Excel default of `xlGeneral` (1) right-aligns numbers and left-aligns text. We override to be explicit so the formatting survives later edits.

---

## 4. Verification workflow

After any `.xlsx` edit, verify by inspecting the XML — don't trust the script's success message alone.

### Steps

1. Unzip a copy of the output file to `$env:TEMP`:
   ```powershell
   $tempDir = "$env:TEMP\xlsx_verify_$(Get-Random)"
   New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
   Copy-Item -LiteralPath ".\<output>.xlsx" -Destination "$tempDir\book.zip"
   Expand-Archive -LiteralPath "$tempDir\book.zip" -DestinationPath "$tempDir\extracted" -Force
   ```
2. Read the relevant XML files (path is outside the restricted folder, so `Read` works):
   - `xl/worksheets/sheet1.xml` — cell values, style references (`s="N"`), the `<dimension ref="...">` range.
   - `xl/styles.xml` — the `<cellXfs>` table maps `s="N"` → font/fill/border/numFmt/alignment.
   - `xl/sharedStrings.xml` — confirms no stale strings (e.g., a "Sheet1" title that should have been cleared).
3. Cross-reference each cell's `s="N"` against `cellXfs[N]` against `fonts[fontId]`, `borders[borderId]`, `numFmts[numFmtId]`.

### Checklist (use this when reviewing)

- [ ] Output file exists at expected path.
- [ ] Cells outside the table range are cleared (no orphan `<c>` entries; sharedStrings has no stale labels).
- [ ] Header cellXfs reference a font with `<b/>` + correct `color rgb="..."`.
- [ ] Header cellXfs have `alignment horizontal="center"`.
- [ ] Text-column cellXfs have `alignment horizontal="left"`.
- [ ] Money-column cellXfs have `alignment horizontal="right"` + numFmt formatCode containing the dollar format.
- [ ] Borders applied on all four sides (and inner gridlines if expected) — check `borderId` resolves to a border with thin lines.
- [ ] `<dimension ref="...">` matches the new table range, not the old one.

### Independent QA (optional but recommended for non-trivial edits)

Spawn a `general-purpose` subagent with the user's verbatim requirements + the planned decisions, and have it run the verification checklist independently. The subagent gets no context from the implementing session, so its PASS/FAIL is a real second opinion. (Did this for the 2026-05-24 Excel job — caught nothing, but worth the ~20s.)

---

## 5. Known files in this folder

- `Claude test excel.xlsx` — original test workbook, do not modify.
- `Claude test excel - formatted.xlsx` — output of the 2026-05-24 formatting pass.
- `CLAUDEtest.md` — this file.
