# KimiXlsx Code Map

Decompiled source: [`KimiXlsx_decompiled.cs`](./KimiXlsx_decompiled.cs) (4,912 lines)

## Entry Point

| Line | Symbol | Description |
|------|--------|-------------|
| 39 | `Program` | Main class, command router |
| 59 | `Program.Main` | Parses `args[0]`, dispatches to command via switch |

## Commands

### ChartVerifyCommand (L138–526)
Verifies charts contain actual data, not empty shells.

| Line | Method | Description |
|------|--------|-------------|
| 153 | `Run` | CLI entry: parses `--json`, `--verbose`, `--debug` |
| 180 | `VerifyChartData` | Opens xlsx as ZipArchive, iterates `xl/charts/*.xml` |
| 254 | `VerifySingleChart` | Parses one chart XML: detects type, counts series/categories/data points, checks for all-zero data |

Models: `ChartResult` (L96), `VerificationResult` (L122)

### InspectCommand (L577–974)
Analyzes Excel structure → JSON output.

| Line | Method | Description |
|------|--------|-------------|
| 587 | `Run` | CLI entry: parses `--pretty`, `--output` |
| 654 | `InspectExcel` | Opens with ClosedXML, reads all sheets into cell dict, calls `DetectTables` per sheet |
| 784 | `DetectTables` | Scans cell grid for contiguous rectangular regions |
| 820 | `ExpandTableRegion` | Flood-fills from a seed cell to find table boundaries |
| 888 | `AnalyzeTableRegion` | Determines header row, data range, column count for a detected table |
| 942 | `LooksLikeHeader` | Heuristic: checks if row has known header keywords (date/name/amount/日期/金额 etc.), all-string, distinct from data rows |

Models: `TableInfo` (L527), `SheetInfo` (L553), `InspectionResult` (L567)

### PivotCommand (L975–3310)
Creates PivotTable + chart via pure OpenXML SDK. Largest command (2,372 lines).

| Line | Method | Description |
|------|--------|-------------|
| 989 | `Run` | CLI entry: parses `--source`, `--location`, `--values`, `--rows`, `--cols`, `--filters`, `--name`, `--style`, `--chart` |
| 1107 | `PrintUsage` | Prints full pivot usage/examples |
| 1112 | `CreatePivotTable` | Orchestrator: validates args, opens doc, calls `ReadSourceData` → `CreatePivotTableParts` → `FixPivotCachePaths` |
| 1172 | `GetWorksheetPart` | Finds WorksheetPart by sheet name |
| 1188 | `GetOrCreateWorksheetPart` | Gets or creates target sheet for pivot placement |
| 1238 | `ReadSourceData` | Reads source range cells, resolves shared strings, detects column data types |
| 1301 | `LoadSharedStrings` | Reads `xl/sharedStrings.xml` |
| 1321 | `GetCellValue` | Resolves a Cell to its typed value (string/number/boolean/shared string) |
| 1381 | `ParseFieldList` | Splits comma-separated field names |
| 1393 | `ParseValueFields` | Parses `"Field:sum,Field2:avg"` into (field, function) tuples |
| 1476 | `CreatePivotTableParts` | **Core**: builds PivotCacheDefinition, PivotCacheRecords, PivotTableDefinition, all OpenXML parts. Handles row/col/filter/data fields, styles, chart creation |
| 2190 | `CreateChart` | Adds DrawingsPart + ChartPart to worksheet, positions the chart via TwoCellAnchor |
| 2333 | `GenerateChartContent` | Aggregates data by row fields, dispatches to bar/line/pie generator |
| 2505 | `GenerateBarChart` | Builds `<c:barChart>` with series, axes, gridlines |
| 2592 | `GenerateLineChart` | Builds `<c:lineChart>` with smooth lines, markers |
| 2688 | `GeneratePieChart` | Builds `<c:pieChart>` with data labels showing percent |
| 2784 | `AppendCategoryAndValues` | Shared helper: appends `<c:cat>` + `<c:val>` to a series element |
| 2846 | `AppendDataLabels` | Adds data label config to chart element |
| 2896 | `AppendCategoryAxis` | Builds X-axis with tick marks, label position, gridlines |
| 2997 | `AppendValueAxis` | Builds Y-axis |
| 3087 | `ParseCellReference` | `"B5"` → `(col:2, row:5)` |
| 3097 | `GetFunctionName` | `DataConsolidateFunctionValues.Sum` → `"Sum"` |
| 3178 | `FixPivotCachePaths` | Post-save fix: moves pivotCache from nested path to `xl/pivotCache/`, updates .rels and `[Content_Types].xml` |
| 3233 | `FixRelationshipFile` | Rewrites .rels XML to update pivotCache Target paths |
| 3264 | `FixContentTypesFile` | Rewrites `[Content_Types].xml` to update pivotCache PartNames |
| 3283 | `MakeRelativePath` | Computes relative path between two absolute paths |

### RecheckCommand (L3347–3792)
Recalculates via LibreOffice, then scans for errors.

| Line | Method | Description |
|------|--------|-------------|
| 3359 | `Run` | CLI entry: parses `--no-recalc`, timeout arg |
| 3383 | `GetMacroDirectory` | Platform-specific LibreOffice macro path (macOS vs Linux) |
| 3397 | `IsMacroConfigured` | Checks if `Module1.xba` exists |
| 3414 | `SetupLibreOfficeMacro` | Writes StarBasic macro (`calculateAll` + `store` + `close`) |
| 3453 | `RecalculateWithLibreOffice` | Spawns `soffice --headless` with the macro, waits with timeout |
| 3496 | `IsImplicitArrayFormula` | Regex check for `MATCH(TRUE(),...>)` patterns that fail in Excel |
| 3514 | `ScanWithOoxml` | Opens xlsx with OpenXML SDK, scans all cells for `#DIV/0!` etc., zero values, implicit array formulas |
| 3595 | `Recheck` | Orchestrator: setup macro → recalc → scan → return result |

Models: `RecheckResult` (L3311), `ImplicitArrayFormulaInfo` (L3327), `ErrorInfo` (L3335), `ZeroValueInfo` (L3341)

### ReferenceCheckCommand (L3817–4143)
Detects formula reference issues using ClosedXML.

| Line | Method | Description |
|------|--------|-------------|
| 3831 | `Run` | CLI entry, calls `ValidateFormulas`, prints YAML output |
| 3843 | `ExtractCellReferences` | Regex extracts all `A1:B10` style refs from a formula |
| 3849 | `NormalizeFormula` | Replaces row/col numbers with placeholders for pattern comparison |
| 3859 | `AnalyzeFormulaReferences` | Checks each formula cell for: oversized ranges (ref beyond data), header inclusion (row 1), small aggregates (SUM of ≤2 cells) |
| 3927 | `CheckFormulaConsistency` | Groups formulas by column, flags cells whose normalized pattern differs from the majority |
| 3973 | `ValidateFormulas` | Orchestrator: opens with ClosedXML, detects data bounds, runs both checks per sheet |

Models: `Issue` (L3793), `ValidationResult` (L3807)

### ValidateCommand (L4178–4912)
OpenXML validation with smart error classification.

| Line | Method | Description |
|------|--------|-------------|
| 4178 | `SafeToIgnorePatterns` | 39 regexes for known openpyxl quirks (font/fill/border child element ordering) |
| 4193 | `NeverIgnorePatterns` | 19 regexes that are always critical (pivotTable, chart, corrupted, missing parts) |
| 4199 | `IncompatibleFunctions` | 42 Excel 365/Google Sheets-only functions (XLOOKUP, FILTER, UNIQUE, LAMBDA, etc.) |
| 4203 | `Run` | CLI entry: parses `--json`, `--strict`, `--lenient`, `--delete-invalid`, `--quiet` |
| 4266 | `ClassifyError` | Routes each error → critical / safe-to-ignore / unknown |
| 4275 | `CheckAbsolutePathsInRels` | Scans .rels files for absolute Target paths (breaks Excel) |
| 4310 | `CheckChartStructureIssues` | Validates chart XML: point idx bounds, category/value count mismatches |
| 4396 | `CheckPivotTableIndexBounds` | Validates pivot XML: rowItem/colItem index vs field item count |
| 4527 | `CheckIncompatibleFormulas` | Scans all cell formulas for incompatible function names |
| 4610 | `ValidateOpenXml` | **Core**: runs `OpenXmlValidator` (Office 2013), classifies errors, runs all 4 extra checks, determines pass/fail/warnings status |
| 4796 | `PrintReport` | Formats human-readable validation output with emoji status |

Models: `ValidationIssue` (L4144), `OpenXmlValidationResult` (L4158)
