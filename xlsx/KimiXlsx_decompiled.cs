using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Drawing.Spreadsheet;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using KimiXlsx.Commands;

[assembly: CompilationRelaxations(8)]
[assembly: RuntimeCompatibility(WrapNonExceptionThrows = true)]
[assembly: Debuggable(DebuggableAttribute.DebuggingModes.IgnoreSymbolStoreSequencePoints)]
[assembly: TargetFramework(".NETCoreApp,Version=v8.0", FrameworkDisplayName = ".NET 8.0")]
[assembly: AssemblyCompany("KimiXlsx")]
[assembly: AssemblyConfiguration("Release")]
[assembly: AssemblyFileVersion("1.0.0.0")]
[assembly: AssemblyInformationalVersion("1.0.0+a34d6b7e4d9147234fe979fead3140297b55eca8")]
[assembly: AssemblyProduct("KimiXlsx")]
[assembly: AssemblyTitle("KimiXlsx")]
[assembly: AssemblyVersion("1.0.0.0")]
[module: RefSafetyRules(11)]
namespace KimiXlsx
{
	internal class Program
	{
		private static void PrintHelp()
		{
			Console.WriteLine("\nKimiXlsx - Excel Manipulation Tool (.NET 8.0)\n=============================================\n\nUsage: dotnet run --project KimiXlsx -- <command> [arguments]\n\nCommands:\n  validate <file.xlsx> [--json] [--strict] [--delete-invalid]\n      ⚠\ufe0f  MANDATORY: OpenXML structure validation.\n      Files that fail this check CANNOT be opened by MS Excel.\n      Run this BEFORE delivering any Excel file.\n\n  pivot <input.xlsx> <output.xlsx> --source --location --values [options]\n      Create PivotTable using pure OpenXML SDK.\n      Required: --source \"Sheet!A1:Z100\" --location \"Sheet!A3\" --values \"Field:sum\"\n      Optional: --rows, --cols, --filters, --name\n\n  reference-check <file.xlsx>\n      Check formula references for errors and consistency issues.\n\n  recheck <file.xlsx> [timeout_seconds]\n      Recalculate formulas via LibreOffice and scan for errors.\n      Requires LibreOffice installed with 'soffice' in PATH.\n\n  inspect <file.xlsx> [--pretty/-p] [--output/-o <file.json>]\n      Analyze Excel file structure (sheets, tables, headers).\n\n  chart-verify <file.xlsx> [--verbose/-v] [--json]\n      Verify that all charts have actual data content.\n\n  help\n      Show this help message.\n\nExamples:\n  dotnet run --project KimiXlsx -- reference-check data.xlsx\n  dotnet run --project KimiXlsx -- inspect data.xlsx --pretty\n");
		}

		private static int ShowHelp()
		{
			PrintHelp();
			return 0;
		}

		private static int UnknownCommand(string command)
		{
			Console.WriteLine("Unknown command: " + command);
			PrintHelp();
			return 1;
		}

		private static int Main(string[] args)
		{
			if (args.Length == 0)
			{
				PrintHelp();
				return 1;
			}
			string text = args[0].ToLower();
			string[] args2 = args.Skip(1).ToArray();
			switch (text)
			{
			case "validate":
				return ValidateCommand.Run(args2);
			case "pivot":
				return PivotCommand.Run(args2);
			case "refcheck":
			case "reference-check":
				return ReferenceCheckCommand.Run(args2);
			case "recheck":
				return RecheckCommand.Run(args2);
			case "inspect":
				return InspectCommand.Run(args2);
			case "chart-verify":
			case "chartverify":
				return ChartVerifyCommand.Run(args2);
			case "help":
			case "--help":
			case "-h":
				return ShowHelp();
			default:
				return UnknownCommand(text);
			}
		}
	}
}
namespace KimiXlsx.Commands
{
	public class ChartResult
	{
		public string File { get; set; } = "";

		public string Name { get; set; } = "";

		public bool HasData { get; set; }

		public string? ChartType { get; set; }

		public int SeriesCount { get; set; }

		public int DataPoints { get; set; }

		public int NonZeroDataPoints { get; set; }

		public int CategoryCount { get; set; }

		public bool HasCategories { get; set; }

		public bool HasValues { get; set; }

		public bool HasMeaningfulData { get; set; }

		public List<string> Issues { get; set; } = new List<string>();
	}
	public class VerificationResult
	{
		public string File { get; set; } = "";

		public bool Valid { get; set; } = true;

		public int TotalCharts { get; set; }

		public List<ChartResult> EmptyCharts { get; set; } = new List<ChartResult>();

		public List<ChartResult> ValidCharts { get; set; } = new List<ChartResult>();

		public List<ChartResult> ChartsWithNoData { get; set; } = new List<ChartResult>();

		public List<string> Errors { get; set; } = new List<string>();
	}
	public static class ChartVerifyCommand
	{
		private static readonly XNamespace ChartNs = "http://schemas.openxmlformats.org/drawingml/2006/chart";

		private static readonly Dictionary<string, string> ChartTypes = new Dictionary<string, string>
		{
			{ "barChart", "bar" },
			{ "lineChart", "line" },
			{ "pieChart", "pie" },
			{ "areaChart", "area" },
			{ "scatterChart", "scatter" },
			{ "doughnutChart", "doughnut" },
			{ "radarChart", "radar" }
		};

		public static int Run(string[] args)
		{
			if (args.Length < 1)
			{
				Console.WriteLine("Usage: KimiXlsx chart-verify <excel_file> [--json] [--verbose/-v] [--debug]");
				return 1;
			}
			string filePath = args[0];
			bool num = args.Contains("--json");
			bool verbose = args.Contains("--verbose") || args.Contains("-v");
			bool debug = args.Contains("--debug");
			VerificationResult verificationResult = VerifyChartData(filePath, debug);
			if (num)
			{
				JsonSerializerOptions options = new JsonSerializerOptions
				{
					WriteIndented = true
				};
				Console.WriteLine(JsonSerializer.Serialize(verificationResult, options));
			}
			else
			{
				PrintReport(verificationResult, verbose);
			}
			return (!verificationResult.Valid) ? 1 : 0;
		}

		public static VerificationResult VerifyChartData(string filePath, bool debug = false)
		{
			VerificationResult verificationResult = new VerificationResult
			{
				File = filePath
			};
			try
			{
				using ZipArchive zipArchive = ZipFile.OpenRead(filePath);
				if (debug)
				{
					Console.WriteLine("[DEBUG] All entries in archive:");
					foreach (ZipArchiveEntry item in zipArchive.Entries.Take(50))
					{
						Console.WriteLine("  - " + item.FullName);
					}
					if (zipArchive.Entries.Count > 50)
					{
						Console.WriteLine($"  ... and {zipArchive.Entries.Count - 50} more");
					}
				}
				List<ZipArchiveEntry> list = zipArchive.Entries.Where(delegate(ZipArchiveEntry e)
				{
					string text = e.FullName.Replace('\\', '/').ToLowerInvariant();
					string fileName = Path.GetFileName(text);
					return text.Contains("/charts/") && fileName.StartsWith("chart") && fileName.EndsWith(".xml") && !fileName.Contains("colors") && !fileName.Contains("style");
				}).ToList();
				if (debug)
				{
					Console.WriteLine($"[DEBUG] Found {list.Count} chart files:");
					foreach (ZipArchiveEntry item2 in list)
					{
						Console.WriteLine("  - " + item2.FullName);
					}
				}
				verificationResult.TotalCharts = list.Count;
				if (list.Count == 0)
				{
					verificationResult.Errors.Add("No charts found in workbook");
					return verificationResult;
				}
				foreach (ZipArchiveEntry item3 in list)
				{
					ChartResult chartResult = VerifySingleChart(zipArchive, item3);
					if (chartResult.HasData)
					{
						if (chartResult.HasMeaningfulData)
						{
							verificationResult.ValidCharts.Add(chartResult);
							continue;
						}
						verificationResult.ChartsWithNoData.Add(chartResult);
						verificationResult.Valid = false;
					}
					else
					{
						verificationResult.EmptyCharts.Add(chartResult);
						verificationResult.Valid = false;
					}
				}
			}
			catch (InvalidDataException)
			{
				verificationResult.Valid = false;
				verificationResult.Errors.Add("File is not a valid ZIP/XLSX archive");
			}
			catch (Exception ex2)
			{
				verificationResult.Valid = false;
				verificationResult.Errors.Add("Error reading file: " + ex2.Message);
			}
			return verificationResult;
		}

		private static ChartResult VerifySingleChart(ZipArchive archive, ZipArchiveEntry chartEntry)
		{
			string fileName = Path.GetFileName(chartEntry.FullName);
			ChartResult chartResult = new ChartResult
			{
				File = chartEntry.FullName,
				Name = fileName
			};
			try
			{
				XElement xElement = XDocument.Load(chartEntry.Open()).Descendants(ChartNs + "chart").FirstOrDefault();
				if (xElement == null)
				{
					chartResult.Issues.Add("No <c:chart> element found");
					return chartResult;
				}
				XElement xElement2 = xElement.Descendants(ChartNs + "plotArea").FirstOrDefault();
				if (xElement2 == null)
				{
					chartResult.Issues.Add("No <c:plotArea> element found");
					return chartResult;
				}
				foreach (KeyValuePair<string, string> chartType in ChartTypes)
				{
					chartType.Deconstruct(out var key, out var value);
					string text = key;
					string text2 = value;
					XElement xElement3 = xElement2.Descendants(ChartNs + text).FirstOrDefault();
					if (xElement3 == null)
					{
						continue;
					}
					chartResult.ChartType = text2;
					List<XElement> list = xElement3.Descendants(ChartNs + "ser").ToList();
					chartResult.SeriesCount = list.Count;
					if (list.Count == 0)
					{
						chartResult.Issues.Add("No <c:ser> (series) elements in " + text2 + " chart");
						continue;
					}
					foreach (XElement item in list)
					{
						XElement xElement4 = item.Descendants(ChartNs + "cat").FirstOrDefault();
						if (xElement4 != null)
						{
							XElement xElement5 = xElement4.Descendants(ChartNs + "strRef").FirstOrDefault();
							if (xElement5 != null)
							{
								XElement xElement6 = xElement5.Descendants(ChartNs + "f").FirstOrDefault();
								if (xElement6 != null && !string.IsNullOrEmpty(xElement6.Value) && xElement6.Value != "[0]!categories")
								{
									chartResult.HasCategories = true;
								}
								foreach (XElement item2 in xElement5.Descendants(ChartNs + "strCache").FirstOrDefault()?.Descendants(ChartNs + "pt").ToList() ?? new List<XElement>())
								{
									XElement xElement7 = item2.Element(ChartNs + "v");
									if (xElement7 != null && !string.IsNullOrWhiteSpace(xElement7.Value))
									{
										chartResult.CategoryCount++;
									}
								}
								if (chartResult.CategoryCount > 0)
								{
									chartResult.HasCategories = true;
								}
							}
							XElement xElement8 = xElement4.Descendants(ChartNs + "strLit").FirstOrDefault();
							if (xElement8 != null)
							{
								foreach (XElement item3 in xElement8.Descendants(ChartNs + "pt").ToList())
								{
									XElement xElement9 = item3.Element(ChartNs + "v");
									if (xElement9 != null && !string.IsNullOrWhiteSpace(xElement9.Value))
									{
										chartResult.CategoryCount++;
									}
								}
								if (chartResult.CategoryCount > 0)
								{
									chartResult.HasCategories = true;
								}
							}
							XElement xElement10 = xElement4.Descendants(ChartNs + "numRef").FirstOrDefault();
							if (xElement10 != null)
							{
								XElement xElement11 = xElement10.Descendants(ChartNs + "f").FirstOrDefault();
								if (xElement11 != null && !string.IsNullOrEmpty(xElement11.Value) && xElement11.Value != "[0]!categories")
								{
									chartResult.HasCategories = true;
								}
								List<XElement> list2 = xElement10.Descendants(ChartNs + "numCache").FirstOrDefault()?.Descendants(ChartNs + "pt").ToList() ?? new List<XElement>();
								if (list2.Count > 0)
								{
									chartResult.HasCategories = true;
									chartResult.CategoryCount += list2.Count;
								}
							}
							XElement xElement12 = xElement4.Descendants(ChartNs + "numLit").FirstOrDefault();
							if (xElement12 != null)
							{
								List<XElement> list3 = xElement12.Descendants(ChartNs + "pt").ToList();
								if (list3.Count > 0)
								{
									chartResult.HasCategories = true;
									chartResult.CategoryCount += list3.Count;
								}
							}
						}
						XElement xElement13 = item.Descendants(ChartNs + "val").FirstOrDefault();
						if (xElement13 != null)
						{
							XElement xElement14 = xElement13.Descendants(ChartNs + "numRef").FirstOrDefault();
							if (xElement14 != null)
							{
								XElement xElement15 = xElement14.Descendants(ChartNs + "f").FirstOrDefault();
								if (xElement15 != null && !string.IsNullOrEmpty(xElement15.Value) && xElement15.Value != "0")
								{
									chartResult.HasValues = true;
								}
								List<XElement> list4 = xElement14.Descendants(ChartNs + "numCache").FirstOrDefault()?.Descendants(ChartNs + "pt").ToList() ?? new List<XElement>();
								chartResult.DataPoints += list4.Count;
								foreach (XElement item4 in list4)
								{
									XElement xElement16 = item4.Element(ChartNs + "v");
									if (xElement16 != null && double.TryParse(xElement16.Value, out var result) && result != 0.0)
									{
										chartResult.NonZeroDataPoints++;
									}
								}
							}
							XElement xElement17 = xElement13.Descendants(ChartNs + "numLit").FirstOrDefault();
							if (xElement17 != null)
							{
								List<XElement> list5 = xElement17.Descendants(ChartNs + "pt").ToList();
								chartResult.DataPoints += list5.Count;
								chartResult.HasValues = list5.Count > 0;
								foreach (XElement item5 in list5)
								{
									XElement xElement18 = item5.Element(ChartNs + "v");
									if (xElement18 != null && double.TryParse(xElement18.Value, out var result2) && result2 != 0.0)
									{
										chartResult.NonZeroDataPoints++;
									}
								}
							}
						}
						XElement xElement19 = item.Descendants(ChartNs + "xVal").FirstOrDefault();
						XElement xElement20 = item.Descendants(ChartNs + "yVal").FirstOrDefault();
						if (xElement19 != null || xElement20 != null)
						{
							chartResult.HasValues = true;
						}
					}
					break;
				}
				chartResult.HasMeaningfulData = chartResult.CategoryCount > 0 || chartResult.NonZeroDataPoints > 0;
				if (chartResult.SeriesCount > 0 && (chartResult.HasValues || chartResult.HasCategories))
				{
					chartResult.HasData = true;
					if (!chartResult.HasMeaningfulData)
					{
						chartResult.Issues.Add("WARNING: Chart structure exists but contains no meaningful data (all zeros or empty)");
					}
				}
				else
				{
					if (chartResult.SeriesCount == 0)
					{
						chartResult.Issues.Add("No series found in chart");
					}
					if (!chartResult.HasValues && !chartResult.HasCategories)
					{
						chartResult.Issues.Add("No category or value references found");
					}
				}
			}
			catch (Exception ex)
			{
				chartResult.Issues.Add("Error: " + ex.Message);
			}
			return chartResult;
		}

		public static void PrintReport(VerificationResult results, bool verbose = false)
		{
			Console.WriteLine(new string('=', 60));
			Console.WriteLine("Chart Data Verification Report");
			Console.WriteLine(new string('=', 60));
			Console.WriteLine("File: " + results.File);
			Console.WriteLine($"Total charts: {results.TotalCharts}");
			Console.WriteLine($"Valid charts (with data): {results.ValidCharts.Count}");
			Console.WriteLine($"Charts with NO DATA: {results.ChartsWithNoData.Count}");
			Console.WriteLine($"Empty/broken charts: {results.EmptyCharts.Count}");
			Console.WriteLine(new string('=', 60));
			if (results.Errors.Count > 0)
			{
				Console.WriteLine("\nERRORS:");
				foreach (string error in results.Errors)
				{
					Console.WriteLine("   - " + error);
				}
			}
			if (results.ChartsWithNoData.Count > 0)
			{
				Console.WriteLine("\n⚠\ufe0f  CHARTS WITH NO MEANINGFUL DATA:");
				Console.WriteLine("   (These charts exist but contain no actual data - they will appear empty in Excel)");
				foreach (ChartResult chartsWithNoDatum in results.ChartsWithNoData)
				{
					Console.WriteLine("\n   ❌ " + chartsWithNoDatum.Name);
					Console.WriteLine("      Type: " + (chartsWithNoDatum.ChartType ?? "unknown"));
					Console.WriteLine($"      Series count: {chartsWithNoDatum.SeriesCount}");
					Console.WriteLine($"      Categories: {chartsWithNoDatum.CategoryCount}");
					Console.WriteLine($"      Data points: {chartsWithNoDatum.DataPoints} (non-zero: {chartsWithNoDatum.NonZeroDataPoints})");
					if (chartsWithNoDatum.Issues.Count <= 0)
					{
						continue;
					}
					Console.WriteLine("      Issues:");
					foreach (string issue in chartsWithNoDatum.Issues)
					{
						Console.WriteLine("         - " + issue);
					}
				}
			}
			if (results.EmptyCharts.Count > 0)
			{
				Console.WriteLine("\n❌ EMPTY/BROKEN CHARTS:");
				foreach (ChartResult emptyChart in results.EmptyCharts)
				{
					Console.WriteLine("\n   " + emptyChart.Name);
					Console.WriteLine("      Type: " + (emptyChart.ChartType ?? "unknown"));
					Console.WriteLine($"      Series count: {emptyChart.SeriesCount}");
					Console.WriteLine($"      Has categories: {emptyChart.HasCategories}");
					Console.WriteLine($"      Has values: {emptyChart.HasValues}");
					if (emptyChart.Issues.Count <= 0)
					{
						continue;
					}
					Console.WriteLine("      Issues:");
					foreach (string issue2 in emptyChart.Issues)
					{
						Console.WriteLine("         - " + issue2);
					}
				}
			}
			if (verbose && results.ValidCharts.Count > 0)
			{
				Console.WriteLine("\n✅ VALID CHARTS:");
				foreach (ChartResult validChart in results.ValidCharts)
				{
					Console.WriteLine("\n   " + validChart.Name);
					Console.WriteLine("      Type: " + validChart.ChartType);
					Console.WriteLine($"      Series count: {validChart.SeriesCount}");
					Console.WriteLine($"      Categories: {validChart.CategoryCount}");
					Console.WriteLine($"      Data points: {validChart.DataPoints} (non-zero: {validChart.NonZeroDataPoints})");
				}
			}
			Console.WriteLine("\n" + new string('=', 60));
			if (results.Valid)
			{
				Console.WriteLine("RESULT: ✅ All charts have meaningful data");
			}
			else if (results.ChartsWithNoData.Count > 0)
			{
				Console.WriteLine("RESULT: ❌ FAILED - Some charts have no meaningful data (empty charts)");
			}
			else
			{
				Console.WriteLine("RESULT: ❌ FAILED - Some charts are empty or have issues");
			}
			Console.WriteLine(new string('=', 60) + "\n");
		}
	}
	public class TableInfo
	{
		public string Range { get; set; } = "";

		public int StartRow { get; set; }

		public int EndRow { get; set; }

		public string StartCol { get; set; } = "";

		public string EndCol { get; set; } = "";

		public int RowCount { get; set; }

		public int ColCount { get; set; }

		public int? HeaderRow { get; set; }

		public List<string> Headers { get; set; } = new List<string>();

		public int DataStartRow { get; set; }

		public int DataEndRow { get; set; }

		public int? TotalRow { get; set; }
	}
	public class SheetInfo
	{
		public string Name { get; set; } = "";

		public List<TableInfo> Tables { get; set; } = new List<TableInfo>();

		public int TotalRows { get; set; }

		public int TotalCols { get; set; }

		public string? DataRange { get; set; }

		public string? Error { get; set; }
	}
	public class InspectionResult
	{
		public string Status { get; set; } = "success";

		public string File { get; set; } = "";

		public List<SheetInfo> Sheets { get; set; } = new List<SheetInfo>();

		public string? Message { get; set; }
	}
	public static class InspectCommand
	{
		private static readonly string[] TotalKeywords = new string[7] { "total", "sum", "grand total", "合计", "总计", "小计", "总结" };

		private static readonly string[] HeaderKeywords = new string[14]
		{
			"id", "name", "date", "amount", "total", "price", "quantity", "日期", "名称", "金额",
			"数量", "编号", "类型", "状态"
		};

		public static int Run(string[] args)
		{
			if (args.Length < 1)
			{
				Console.WriteLine("Usage: KimiXlsx inspect <input.xlsx> [--output/-o <file.json>] [--pretty/-p]");
				return 1;
			}
			string filePath = args[0];
			string text = null;
			bool writeIndented = false;
			for (int i = 1; i < args.Length; i++)
			{
				if ((args[i] == "--output" || args[i] == "-o") && i + 1 < args.Length)
				{
					text = args[++i];
				}
				else if (args[i] == "--pretty" || args[i] == "-p")
				{
					writeIndented = true;
				}
			}
			InspectionResult inspectionResult = InspectExcel(filePath);
			JsonSerializerOptions options = new JsonSerializerOptions
			{
				WriteIndented = writeIndented,
				PropertyNamingPolicy = JsonNamingPolicy.CamelCase
			};
			string text2 = JsonSerializer.Serialize(inspectionResult, options);
			if (text != null)
			{
				File.WriteAllText(text, text2);
				Console.WriteLine("Structure saved to: " + text);
			}
			else
			{
				Console.WriteLine(text2);
			}
			return (!(inspectionResult.Status == "success")) ? 1 : 0;
		}

		public static string IndexToColumn(int idx)
		{
			string text = "";
			for (idx++; idx > 0; idx /= 26)
			{
				idx--;
				text = (char)(65 + idx % 26) + text;
			}
			return text;
		}

		public static int ColumnToIndex(string col)
		{
			int num = 0;
			string text = col.ToUpper();
			foreach (char c in text)
			{
				num = num * 26 + (c - 65 + 1);
			}
			return num - 1;
		}

		public static string MakeRange(int startCol, int startRow, int endCol, int endRow)
		{
			return $"{IndexToColumn(startCol)}{startRow}:{IndexToColumn(endCol)}{endRow}";
		}

		public static InspectionResult InspectExcel(string filePath)
		{
			//IL_002c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0032: Expected O, but got Unknown
			if (!File.Exists(filePath))
			{
				return new InspectionResult
				{
					Status = "error",
					Message = "File not found: " + filePath
				};
			}
			try
			{
				XLWorkbook val = new XLWorkbook(filePath);
				try
				{
					InspectionResult inspectionResult = new InspectionResult
					{
						File = Path.GetFileName(filePath)
					};
					foreach (IXLWorksheet item2 in (IEnumerable<IXLWorksheet>)val.Worksheets)
					{
						SheetInfo item = AnalyzeSheet(item2);
						inspectionResult.Sheets.Add(item);
					}
					return inspectionResult;
				}
				finally
				{
					((IDisposable)val)?.Dispose();
				}
			}
			catch (Exception ex)
			{
				return new InspectionResult
				{
					Status = "error",
					Message = ex.Message
				};
			}
		}

		private unsafe static SheetInfo AnalyzeSheet(IXLWorksheet ws)
		{
			//IL_00f6: Unknown result type (might be due to invalid IL or missing references)
			//IL_00fb: Unknown result type (might be due to invalid IL or missing references)
			//IL_0121: Unknown result type (might be due to invalid IL or missing references)
			//IL_0126: Unknown result type (might be due to invalid IL or missing references)
			//IL_0108: Unknown result type (might be due to invalid IL or missing references)
			//IL_010d: Unknown result type (might be due to invalid IL or missing references)
			//IL_014c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0151: Unknown result type (might be due to invalid IL or missing references)
			//IL_0133: Unknown result type (might be due to invalid IL or missing references)
			//IL_0138: Unknown result type (might be due to invalid IL or missing references)
			//IL_0172: Unknown result type (might be due to invalid IL or missing references)
			//IL_0177: Unknown result type (might be due to invalid IL or missing references)
			//IL_015e: Unknown result type (might be due to invalid IL or missing references)
			//IL_0163: Unknown result type (might be due to invalid IL or missing references)
			SheetInfo sheetInfo = new SheetInfo
			{
				Name = ws.Name
			};
			IXLCell val = ((IXLRangeBase)ws).FirstCellUsed();
			IXLCell val2 = ((IXLRangeBase)ws).LastCellUsed();
			if (val == null || val2 == null)
			{
				sheetInfo.TotalRows = 0;
				sheetInfo.TotalCols = 0;
				return sheetInfo;
			}
			int rowNumber = val.Address.RowNumber;
			int rowNumber2 = val2.Address.RowNumber;
			int columnNumber = val.Address.ColumnNumber;
			int columnNumber2 = val2.Address.ColumnNumber;
			sheetInfo.TotalRows = rowNumber2 - rowNumber + 1;
			sheetInfo.TotalCols = columnNumber2 - columnNumber + 1;
			sheetInfo.DataRange = MakeRange(columnNumber - 1, rowNumber, columnNumber2 - 1, rowNumber2);
			Dictionary<(int, int), object> dictionary = new Dictionary<(int, int), object>();
			foreach (IXLCell item2 in (IEnumerable<IXLCell>)((IXLRangeBase)ws).CellsUsed())
			{
				int rowNumber3 = item2.Address.RowNumber;
				int item = item2.Address.ColumnNumber - 1;
				object value;
				if (item2.HasFormula)
				{
					value = new
					{
						formula = item2.FormulaA1
					};
				}
				else
				{
					XLCellValue value2 = item2.Value;
					if (((XLCellValue)(ref value2)).IsNumber)
					{
						value2 = item2.Value;
						value = ((XLCellValue)(ref value2)).GetNumber();
					}
					else
					{
						value2 = item2.Value;
						if (((XLCellValue)(ref value2)).IsBoolean)
						{
							value2 = item2.Value;
							value = ((XLCellValue)(ref value2)).GetBoolean();
						}
						else
						{
							value2 = item2.Value;
							if (((XLCellValue)(ref value2)).IsText)
							{
								value2 = item2.Value;
								value = ((XLCellValue)(ref value2)).GetText();
							}
							else
							{
								value2 = item2.Value;
								value = ((object)(*(XLCellValue*)(&value2))/*cast due to .constrained prefix*/).ToString();
							}
						}
					}
				}
				dictionary[(rowNumber3, item)] = value;
			}
			List<TableInfo> tables = DetectTables(dictionary, rowNumber, rowNumber2, columnNumber - 1, columnNumber2 - 1);
			sheetInfo.Tables = tables;
			return sheetInfo;
		}

		private static List<TableInfo> DetectTables(Dictionary<(int, int), object> cellsData, int minRow, int maxRow, int minCol, int maxCol)
		{
			List<TableInfo> list = new List<TableInfo>();
			HashSet<(int, int)> hashSet = new HashSet<(int, int)>();
			for (int i = minRow; i <= maxRow; i++)
			{
				for (int j = minCol; j <= maxCol; j++)
				{
					if (hashSet.Contains((i, j)) || !cellsData.ContainsKey((i, j)))
					{
						continue;
					}
					(int, int, int, int)? tuple = ExpandTableRegion(cellsData, i, j, minRow, maxRow, minCol, maxCol);
					if (!tuple.HasValue)
					{
						continue;
					}
					(int, int, int, int) value = tuple.Value;
					int item = value.Item1;
					int item2 = value.Item2;
					int item3 = value.Item3;
					int item4 = value.Item4;
					for (int k = item; k <= item2; k++)
					{
						for (int l = item3; l <= item4; l++)
						{
							hashSet.Add((k, l));
						}
					}
					TableInfo item5 = AnalyzeTableRegion(cellsData, item, item2, item3, item4);
					list.Add(item5);
				}
			}
			return list;
		}

		private static (int, int, int, int)? ExpandTableRegion(Dictionary<(int, int), object> cellsData, int startRow, int startCol, int minRow, int maxRow, int minCol, int maxCol)
		{
			int num = startRow;
			int num2 = startRow;
			int num3 = startCol;
			int num4 = startCol;
			for (int i = startCol; i <= maxCol; i++)
			{
				if (cellsData.ContainsKey((startRow, i)))
				{
					num4 = i;
				}
				else if (i + 1 > maxCol || !cellsData.ContainsKey((startRow, i + 1)))
				{
					break;
				}
			}
			int num5 = startCol - 1;
			while (num5 >= minCol && cellsData.ContainsKey((startRow, num5)))
			{
				num3 = num5;
				num5--;
			}
			int row;
			for (row = startRow + 1; row <= maxRow; row++)
			{
				bool flag = false;
				for (int j = num3; j <= num4; j++)
				{
					if (cellsData.ContainsKey((row, j)))
					{
						flag = true;
						break;
					}
				}
				if (flag)
				{
					num2 = row;
				}
				else if (row + 1 > maxRow || !Enumerable.Range(num3, num4 - num3 + 1).Any((int c) => cellsData.ContainsKey((row + 1, c))))
				{
					break;
				}
			}
			for (int num6 = startRow - 1; num6 >= minRow; num6--)
			{
				bool flag2 = false;
				for (int num7 = num3; num7 <= num4; num7++)
				{
					if (cellsData.ContainsKey((num6, num7)))
					{
						flag2 = true;
						break;
					}
				}
				if (!flag2)
				{
					break;
				}
				num = num6;
			}
			if (num2 - num < 1 || num4 - num3 < 0)
			{
				return null;
			}
			return (num, num2, num3, num4);
		}

		private static TableInfo AnalyzeTableRegion(Dictionary<(int, int), object> cellsData, int minRow, int maxRow, int minCol, int maxCol)
		{
			List<object> list = new List<object>();
			for (int i = minCol; i <= maxCol; i++)
			{
				list.Add(cellsData.GetValueOrDefault((minRow, i)));
			}
			bool flag = LooksLikeHeader(list, cellsData, minRow, maxRow, minCol, maxCol);
			int? totalRow = null;
			for (int num = maxRow; num > minRow; num--)
			{
				object valueOrDefault = cellsData.GetValueOrDefault((num, minCol));
				string str = valueOrDefault as string;
				if (str != null && TotalKeywords.Any((string kw) => str.ToLower().Contains(kw)))
				{
					totalRow = num;
					break;
				}
			}
			string range = MakeRange(minCol, minRow, maxCol, maxRow);
			TableInfo tableInfo = new TableInfo
			{
				Range = range,
				StartRow = minRow,
				EndRow = maxRow,
				StartCol = IndexToColumn(minCol),
				EndCol = IndexToColumn(maxCol),
				RowCount = maxRow - minRow + 1,
				ColCount = maxCol - minCol + 1
			};
			if (flag)
			{
				tableInfo.HeaderRow = minRow;
				tableInfo.Headers = list.Select((object h) => h?.ToString() ?? "").ToList();
				tableInfo.DataStartRow = minRow + 1;
			}
			else
			{
				tableInfo.HeaderRow = null;
				tableInfo.DataStartRow = minRow;
			}
			if (totalRow.HasValue)
			{
				tableInfo.TotalRow = totalRow;
				tableInfo.DataEndRow = totalRow.Value - 1;
			}
			else
			{
				tableInfo.TotalRow = null;
				tableInfo.DataEndRow = maxRow;
			}
			return tableInfo;
		}

		private static bool LooksLikeHeader(List<object?> headerRow, Dictionary<(int, int), object> cellsData, int minRow, int maxRow, int minCol, int maxCol)
		{
			if (headerRow.Count == 0)
			{
				return false;
			}
			bool flag = headerRow.Where((object v) => v != null).All((object v) => v is string);
			if (maxRow > minRow)
			{
				bool flag2 = (from v in (from c in Enumerable.Range(minCol, maxCol - minCol + 1)
						select cellsData.GetValueOrDefault((minRow + 1, c))).ToList()
					where v != null
					select v).Any((object v) => (v is double || v is int || v is long) ? true : false);
				if (flag && flag2)
				{
					return true;
				}
			}
			foreach (object item in headerRow)
			{
				string str = item as string;
				if (str != null && HeaderKeywords.Any((string kw) => str.ToLower().Contains(kw)))
				{
					return true;
				}
			}
			if (flag)
			{
				return headerRow.Count((object v) => v != null) >= 2;
			}
			return false;
		}
	}
	public static class PivotCommand
	{
		private enum CellDataType
		{
			String,
			Number
		}

		private static readonly Dictionary<string, string> PivotStyles = new Dictionary<string, string>
		{
			["monochrome"] = "PivotStyleMedium9",
			["finance"] = "PivotStyleMedium2"
		};

		public static int Run(string[] args)
		{
			if (args.Length < 2)
			{
				PrintUsage();
				return 1;
			}
			string sourceFileName = args[0];
			string text = args[1];
			string text2 = null;
			string text3 = null;
			string rowFields = null;
			string colFields = null;
			string text4 = null;
			string filterFields = null;
			string text5 = "PivotTable1";
			string text6 = "monochrome";
			string text7 = "bar";
			for (int i = 2; i < args.Length; i++)
			{
				switch (args[i])
				{
				case "--source":
					if (i + 1 < args.Length)
					{
						text2 = args[++i];
					}
					break;
				case "--location":
					if (i + 1 < args.Length)
					{
						text3 = args[++i];
					}
					break;
				case "--rows":
					if (i + 1 < args.Length)
					{
						rowFields = args[++i];
					}
					break;
				case "--cols":
					if (i + 1 < args.Length)
					{
						colFields = args[++i];
					}
					break;
				case "--values":
					if (i + 1 < args.Length)
					{
						text4 = args[++i];
					}
					break;
				case "--filters":
					if (i + 1 < args.Length)
					{
						filterFields = args[++i];
					}
					break;
				case "--name":
					if (i + 1 < args.Length)
					{
						text5 = args[++i];
					}
					break;
				case "--style":
					if (i + 1 < args.Length)
					{
						text6 = args[++i].ToLower();
					}
					break;
				case "--chart":
					if (i + 1 < args.Length)
					{
						text7 = args[++i].ToLower();
					}
					break;
				}
			}
			if (string.IsNullOrEmpty(text2))
			{
				Console.WriteLine("Error: --source is required (e.g., --source \"Sheet1!A1:F100\")");
				return 1;
			}
			if (string.IsNullOrEmpty(text3))
			{
				Console.WriteLine("Error: --location is required (e.g., --location \"Summary!A3\")");
				return 1;
			}
			if (string.IsNullOrEmpty(text4))
			{
				Console.WriteLine("Error: --values is required (e.g., --values \"Revenue:sum\")");
				return 1;
			}
			try
			{
				File.Copy(sourceFileName, text, overwrite: true);
				(bool, string) tuple = CreatePivotTable(text, text2, text3, rowFields, colFields, text4, filterFields, text5, text6, text7);
				if (tuple.Item1)
				{
					FixPivotCachePaths(text);
					Console.WriteLine("✅ PivotTable '" + text5 + "' created successfully");
					Console.WriteLine("   Source: " + text2);
					Console.WriteLine("   Location: " + text3);
					Console.WriteLine("   Style: " + text6);
					Console.WriteLine("   Chart: " + text7);
					Console.WriteLine("   Output: " + text);
					return 0;
				}
				Console.WriteLine("❌ Failed to create PivotTable: " + tuple.Item2);
				return 1;
			}
			catch (Exception ex)
			{
				Console.WriteLine("❌ Error: " + ex.Message);
				return 1;
			}
		}

		private static void PrintUsage()
		{
			Console.WriteLine("\nUsage: dotnet run --project KimiXlsx -- pivot <input.xlsx> <output.xlsx> [options]\n\nRequired Options:\n  --source \"Sheet!A1:Z100\"    Source data range\n  --location \"Sheet!A3\"       Where to place the PivotTable\n  --values \"Field:func,...\"   Value fields with aggregation (sum/count/avg/max/min)\n\nOptional:\n  --rows \"Field1,Field2\"      Row fields (comma-separated)\n  --cols \"Field1\"             Column fields (comma-separated)\n  --filters \"Field1\"          Filter fields (comma-separated)\n  --name \"MyPivot\"            PivotTable name (default: PivotTable1)\n  --style \"monochrome|finance\" Style theme (default: monochrome)\n                               monochrome = Black/White/Grey (general analysis)\n                               finance = Blue/White (financial reports)\n  --chart \"bar|line|pie\"      Chart type (default: bar)\n                               bar = Column/Bar chart (category comparison)\n                               line = Line chart (trends over time)\n                               pie = Pie chart (proportion/percentage)\n\nAggregation Functions: sum, count, average, max, min\n\nExamples:\n  dotnet run --project KimiXlsx -- pivot data.xlsx output.xlsx \\\n      --source \"Sales!A1:F100\" --rows \"Product\" --values \"Revenue:sum\" \\\n      --location \"Summary!A3\"\n\n  dotnet run --project KimiXlsx -- pivot data.xlsx output.xlsx \\\n      --source \"Data!A1:H200\" --rows \"Category\" --cols \"Quarter\" \\\n      --values \"Amount:sum,Count:count\" --filters \"Year\" \\\n      --location \"Pivot!B2\" --name \"SalesPivot\" --style \"finance\" --chart \"line\"\n");
		}

		private static (bool Success, string? Error) CreatePivotTable(string filePath, string sourceRange, string location, string? rowFields, string? colFields, string? valueFields, string? filterFields, string pivotName, string styleName, string chartType)
		{
			string builtInStyleName = (PivotStyles.ContainsKey(styleName) ? PivotStyles[styleName] : PivotStyles["monochrome"]);
			Match match = Regex.Match(sourceRange, "^(.+)!([A-Z]+\\d+):([A-Z]+\\d+)$", RegexOptions.IgnoreCase);
			if (!match.Success)
			{
				return (Success: false, Error: "Invalid source range format: " + sourceRange + ". Expected: Sheet!A1:Z100");
			}
			string value = match.Groups[1].Value;
			string text = match.Groups[2].Value + ":" + match.Groups[3].Value;
			Match match2 = Regex.Match(location, "^(.+)!([A-Z]+\\d+)$", RegexOptions.IgnoreCase);
			if (!match2.Success)
			{
				return (Success: false, Error: "Invalid location format: " + location + ". Expected: Sheet!A1");
			}
			string value2 = match2.Groups[1].Value;
			string value3 = match2.Groups[2].Value;
			SpreadsheetDocument val = SpreadsheetDocument.Open(filePath, true);
			try
			{
				WorkbookPart workbookPart = val.WorkbookPart;
				WorksheetPart worksheetPart = GetWorksheetPart(workbookPart, value);
				if (worksheetPart == null)
				{
					return (Success: false, Error: "Source sheet '" + value + "' not found");
				}
				var (list, dataRows, dataTypes) = ReadSourceData(worksheetPart, text, workbookPart);
				if (list.Count == 0)
				{
					return (Success: false, Error: "No headers found in source data");
				}
				List<string> list2 = ParseFieldList(rowFields);
				List<string> list3 = ParseFieldList(colFields);
				List<(string, DataConsolidateFunctionValues)> list4 = ParseValueFields(valueFields);
				List<string> list5 = ParseFieldList(filterFields);
				foreach (string item in list2.Concat(list3).Concat(list4.Select<(string, DataConsolidateFunctionValues), string>(((string Field, DataConsolidateFunctionValues Function) v) => v.Field)).Concat(list5))
				{
					if (!list.Contains<string>(item, StringComparer.OrdinalIgnoreCase))
					{
						return (Success: false, Error: "Field '" + item + "' not found in headers: " + string.Join(", ", list));
					}
				}
				WorksheetPart orCreateWorksheetPart = GetOrCreateWorksheetPart(workbookPart, value2);
				try
				{
					CreatePivotTableParts(workbookPart, orCreateWorksheetPart, value, text, value3, pivotName, list, dataRows, dataTypes, list2, list3, list4, list5, builtInStyleName, chartType);
					((OpenXmlPartRootElement)workbookPart.Workbook).Save();
					return (Success: true, Error: null);
				}
				catch (Exception ex)
				{
					return (Success: false, Error: ex.Message);
				}
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
		}

		private static WorksheetPart? GetWorksheetPart(WorkbookPart workbookPart, string sheetName)
		{
			//IL_0054: Unknown result type (might be due to invalid IL or missing references)
			//IL_005a: Expected O, but got Unknown
			Sheet val = ((OpenXmlElement)workbookPart.Workbook).Descendants<Sheet>().FirstOrDefault((Func<Sheet, bool>)delegate(Sheet s)
			{
				StringValue name = s.Name;
				return name != null && ((OpenXmlComparableSimpleReference<string>)(object)name).Value?.Equals(sheetName, StringComparison.OrdinalIgnoreCase) == true;
			});
			if (val == null || ((OpenXmlComparableSimpleReference<string>)(object)val.Id)?.Value == null)
			{
				return null;
			}
			return (WorksheetPart)((OpenXmlPartContainer)workbookPart).GetPartById(((OpenXmlComparableSimpleReference<string>)(object)val.Id).Value);
		}

		private static WorksheetPart GetOrCreateWorksheetPart(WorkbookPart workbookPart, string sheetName)
		{
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			//IL_001a: Expected O, but got Unknown
			//IL_0023: Unknown result type (might be due to invalid IL or missing references)
			//IL_0028: Unknown result type (might be due to invalid IL or missing references)
			//IL_0034: Unknown result type (might be due to invalid IL or missing references)
			//IL_0041: Expected O, but got Unknown
			//IL_0047: Unknown result type (might be due to invalid IL or missing references)
			//IL_0051: Expected O, but got Unknown
			//IL_0074: Unknown result type (might be due to invalid IL or missing references)
			//IL_007a: Expected O, but got Unknown
			//IL_0094: Unknown result type (might be due to invalid IL or missing references)
			//IL_009e: Expected O, but got Unknown
			//IL_00dd: Unknown result type (might be due to invalid IL or missing references)
			//IL_00e2: Unknown result type (might be due to invalid IL or missing references)
			//IL_00f4: Unknown result type (might be due to invalid IL or missing references)
			//IL_0101: Unknown result type (might be due to invalid IL or missing references)
			//IL_010f: Expected O, but got Unknown
			WorksheetPart worksheetPart = GetWorksheetPart(workbookPart, sheetName);
			if (worksheetPart != null)
			{
				return worksheetPart;
			}
			WorksheetPart val = ((OpenXmlPartContainer)workbookPart).AddNewPart<WorksheetPart>();
			SheetViews val2 = new SheetViews();
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new SheetView
			{
				ShowGridLines = BooleanValue.op_Implicit(false),
				WorkbookViewId = UInt32Value.op_Implicit(0u)
			} });
			val.Worksheet = new Worksheet();
			((OpenXmlElement)val.Worksheet).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val2 });
			((OpenXmlElement)val.Worksheet).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new SheetData() });
			Sheets val3 = ((OpenXmlElement)workbookPart.Workbook).GetFirstChild<Sheets>() ?? ((OpenXmlCompositeElement)workbookPart.Workbook).AppendChild<Sheets>(new Sheets());
			uint num = 1u;
			if (((OpenXmlElement)val3).Elements<Sheet>().Any())
			{
				num = ((OpenXmlElement)val3).Elements<Sheet>().Max((Sheet s) => ((OpenXmlSimpleValue<uint>)(object)s.SheetId)?.Value ?? 0) + 1;
			}
			Sheet val4 = new Sheet
			{
				Id = StringValue.op_Implicit(((OpenXmlPartContainer)workbookPart).GetIdOfPart((OpenXmlPart)(object)val)),
				SheetId = UInt32Value.op_Implicit(num),
				Name = StringValue.op_Implicit(sheetName)
			};
			((OpenXmlElement)val3).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val4 });
			return val;
		}

		private static (List<string> Headers, List<List<object>> DataRows, List<CellDataType> DataTypes) ReadSourceData(WorksheetPart worksheetPart, string range, WorkbookPart workbookPart)
		{
			List<string> list = new List<string>();
			List<List<object>> list2 = new List<List<object>>();
			List<CellDataType> list3 = new List<CellDataType>();
			SheetData firstChild = ((OpenXmlElement)worksheetPart.Worksheet).GetFirstChild<SheetData>();
			if (firstChild == null)
			{
				return (Headers: list, DataRows: list2, DataTypes: list3);
			}
			Match match = Regex.Match(range, "([A-Z]+)(\\d+):([A-Z]+)(\\d+)", RegexOptions.IgnoreCase);
			if (!match.Success)
			{
				return (Headers: list, DataRows: list2, DataTypes: list3);
			}
			int num = ColumnToIndex(match.Groups[1].Value);
			int num2 = int.Parse(match.Groups[2].Value);
			int num3 = ColumnToIndex(match.Groups[3].Value);
			int num4 = int.Parse(match.Groups[4].Value);
			List<string> sharedStringsList = LoadSharedStrings(workbookPart);
			bool flag = true;
			foreach (Row item in ((OpenXmlElement)firstChild).Elements<Row>())
			{
				int num5 = (int)(((OpenXmlSimpleValue<uint>)(object)item.RowIndex)?.Value ?? 0);
				if (num5 < num2 || num5 > num4)
				{
					continue;
				}
				List<object> list4 = new List<object>();
				for (int i = num; i <= num3; i++)
				{
					string cellRef = $"{IndexToColumn(i)}{num5}";
					object cellValue = GetCellValue(((OpenXmlElement)item).Elements<Cell>().FirstOrDefault((Func<Cell, bool>)((Cell c) => ((OpenXmlComparableSimpleReference<string>)(object)((CellType)c).CellReference)?.Value == cellRef)), sharedStringsList);
					if (flag)
					{
						list.Add(cellValue?.ToString() ?? $"Column{i - num + 1}");
					}
					else
					{
						list4.Add(cellValue ?? "");
					}
				}
				if (flag)
				{
					for (int num6 = 0; num6 < list.Count; num6++)
					{
						list3.Add(CellDataType.String);
					}
					flag = false;
					continue;
				}
				list2.Add(list4);
				for (int num7 = 0; num7 < list4.Count && num7 < list3.Count; num7++)
				{
					if (list4[num7] is double || list4[num7] is decimal || list4[num7] is int)
					{
						list3[num7] = CellDataType.Number;
					}
				}
			}
			return (Headers: list, DataRows: list2, DataTypes: list3);
		}

		private static List<string> LoadSharedStrings(WorkbookPart workbookPart)
		{
			List<string> list = new List<string>();
			SharedStringTablePart sharedStringTablePart = workbookPart.SharedStringTablePart;
			if (sharedStringTablePart == null)
			{
				return list;
			}
			SharedStringTable sharedStringTable = sharedStringTablePart.SharedStringTable;
			if (sharedStringTable == null)
			{
				return list;
			}
			foreach (SharedStringItem item in ((OpenXmlElement)sharedStringTable).Elements<SharedStringItem>())
			{
				list.Add(((OpenXmlElement)item).InnerText ?? "");
			}
			return list;
		}

		private static object? GetCellValue(Cell? cell, List<string> sharedStringsList)
		{
			//IL_001b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0026: Unknown result type (might be due to invalid IL or missing references)
			//IL_002b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0046: Unknown result type (might be due to invalid IL or missing references)
			//IL_004b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0095: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a0: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a5: Unknown result type (might be due to invalid IL or missing references)
			//IL_00c0: Unknown result type (might be due to invalid IL or missing references)
			//IL_00c5: Unknown result type (might be due to invalid IL or missing references)
			//IL_0107: Unknown result type (might be due to invalid IL or missing references)
			//IL_0112: Unknown result type (might be due to invalid IL or missing references)
			//IL_0117: Unknown result type (might be due to invalid IL or missing references)
			//IL_0132: Unknown result type (might be due to invalid IL or missing references)
			//IL_0137: Unknown result type (might be due to invalid IL or missing references)
			if (cell == null)
			{
				return null;
			}
			CellValues? val = ((OpenXmlSimpleValue<CellValues>)(object)((CellType)cell).DataType)?.Value;
			CellValues inlineString = CellValues.InlineString;
			if (val.HasValue && (!val.HasValue || val.GetValueOrDefault() == inlineString))
			{
				InlineString inlineString2 = ((CellType)cell).InlineString;
				if (inlineString2 != null)
				{
					return ((OpenXmlElement)inlineString2).InnerText;
				}
				return null;
			}
			if (((CellType)cell).CellValue == null)
			{
				return null;
			}
			string text = ((OpenXmlLeafTextElement)((CellType)cell).CellValue).Text;
			val = ((OpenXmlSimpleValue<CellValues>)(object)((CellType)cell).DataType)?.Value;
			inlineString = CellValues.SharedString;
			if (val.HasValue && (!val.HasValue || val.GetValueOrDefault() == inlineString) && int.TryParse(text, out var result))
			{
				if (result >= 0 && result < sharedStringsList.Count)
				{
					return sharedStringsList[result];
				}
				return null;
			}
			val = ((OpenXmlSimpleValue<CellValues>)(object)((CellType)cell).DataType)?.Value;
			inlineString = CellValues.String;
			if (val.HasValue && (!val.HasValue || val.GetValueOrDefault() == inlineString))
			{
				return text;
			}
			if (double.TryParse(text, out var result2))
			{
				return result2;
			}
			return text;
		}

		private static List<string> ParseFieldList(string? fields)
		{
			if (string.IsNullOrEmpty(fields))
			{
				return new List<string>();
			}
			return (from f in fields.Split(',')
				select f.Trim() into f
				where !string.IsNullOrEmpty(f)
				select f).ToList();
		}

		private static List<(string Field, DataConsolidateFunctionValues Function)> ParseValueFields(string? valueFields)
		{
			//IL_0221: Unknown result type (might be due to invalid IL or missing references)
			//IL_01f0: Unknown result type (might be due to invalid IL or missing references)
			//IL_01f5: Unknown result type (might be due to invalid IL or missing references)
			//IL_01f7: Unknown result type (might be due to invalid IL or missing references)
			//IL_01f9: Unknown result type (might be due to invalid IL or missing references)
			//IL_0204: Unknown result type (might be due to invalid IL or missing references)
			//IL_01a8: Unknown result type (might be due to invalid IL or missing references)
			//IL_01ad: Unknown result type (might be due to invalid IL or missing references)
			//IL_01de: Unknown result type (might be due to invalid IL or missing references)
			//IL_01e3: Unknown result type (might be due to invalid IL or missing references)
			//IL_01d5: Unknown result type (might be due to invalid IL or missing references)
			//IL_01da: Unknown result type (might be due to invalid IL or missing references)
			//IL_01b1: Unknown result type (might be due to invalid IL or missing references)
			//IL_01b6: Unknown result type (might be due to invalid IL or missing references)
			//IL_01c3: Unknown result type (might be due to invalid IL or missing references)
			//IL_01c8: Unknown result type (might be due to invalid IL or missing references)
			//IL_01cc: Unknown result type (might be due to invalid IL or missing references)
			//IL_01d1: Unknown result type (might be due to invalid IL or missing references)
			//IL_01e7: Unknown result type (might be due to invalid IL or missing references)
			//IL_01ec: Unknown result type (might be due to invalid IL or missing references)
			//IL_019f: Unknown result type (might be due to invalid IL or missing references)
			//IL_01a4: Unknown result type (might be due to invalid IL or missing references)
			//IL_01ba: Unknown result type (might be due to invalid IL or missing references)
			//IL_01bf: Unknown result type (might be due to invalid IL or missing references)
			List<(string, DataConsolidateFunctionValues)> list = new List<(string, DataConsolidateFunctionValues)>();
			if (string.IsNullOrEmpty(valueFields))
			{
				return list;
			}
			string[] array = valueFields.Split(',');
			for (int i = 0; i < array.Length; i++)
			{
				string[] array2 = array[i].Trim().Split(':');
				if (array2.Length >= 2)
				{
					DataConsolidateFunctionValues val;
					switch (array2[1].ToLower())
					{
					case "sum":
						val = DataConsolidateFunctionValues.Sum;
						break;
					case "count":
						val = DataConsolidateFunctionValues.Count;
						break;
					case "avg":
					case "average":
						val = DataConsolidateFunctionValues.Average;
						break;
					case "max":
						val = DataConsolidateFunctionValues.Maximum;
						break;
					case "min":
						val = DataConsolidateFunctionValues.Minimum;
						break;
					case "product":
						val = DataConsolidateFunctionValues.Product;
						break;
					case "countnums":
						val = DataConsolidateFunctionValues.CountNumbers;
						break;
					case "stddev":
						val = DataConsolidateFunctionValues.StandardDeviation;
						break;
					case "var":
						val = DataConsolidateFunctionValues.Variance;
						break;
					default:
						val = DataConsolidateFunctionValues.Sum;
						break;
					}
					DataConsolidateFunctionValues item = val;
					list.Add((array2[0].Trim(), item));
				}
				else if (array2.Length == 1)
				{
					list.Add((array2[0].Trim(), DataConsolidateFunctionValues.Sum));
				}
			}
			return list;
		}

		private static void CreatePivotTableParts(WorkbookPart workbookPart, WorksheetPart pivotSheetPart, string sourceSheet, string sourceRef, string pivotCell, string pivotName, List<string> headers, List<List<object>> dataRows, List<CellDataType> dataTypes, List<string> rowFields, List<string> colFields, List<(string Field, DataConsolidateFunctionValues Function)> valueFields, List<string> filterFields, string builtInStyleName, string chartType)
		{
			//IL_00b3: Unknown result type (might be due to invalid IL or missing references)
			//IL_00b8: Unknown result type (might be due to invalid IL or missing references)
			//IL_00c4: Unknown result type (might be due to invalid IL or missing references)
			//IL_00d0: Unknown result type (might be due to invalid IL or missing references)
			//IL_00dc: Unknown result type (might be due to invalid IL or missing references)
			//IL_00e8: Unknown result type (might be due to invalid IL or missing references)
			//IL_00f4: Unknown result type (might be due to invalid IL or missing references)
			//IL_0100: Unknown result type (might be due to invalid IL or missing references)
			//IL_0114: Expected O, but got Unknown
			//IL_0114: Unknown result type (might be due to invalid IL or missing references)
			//IL_0119: Unknown result type (might be due to invalid IL or missing references)
			//IL_011a: Unknown result type (might be due to invalid IL or missing references)
			//IL_012b: Expected O, but got Unknown
			//IL_0135: Unknown result type (might be due to invalid IL or missing references)
			//IL_013a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0146: Unknown result type (might be due to invalid IL or missing references)
			//IL_0153: Expected O, but got Unknown
			//IL_019e: Unknown result type (might be due to invalid IL or missing references)
			//IL_01a3: Unknown result type (might be due to invalid IL or missing references)
			//IL_01b7: Expected O, but got Unknown
			//IL_0299: Unknown result type (might be due to invalid IL or missing references)
			//IL_029e: Unknown result type (might be due to invalid IL or missing references)
			//IL_02b2: Unknown result type (might be due to invalid IL or missing references)
			//IL_02c0: Expected O, but got Unknown
			//IL_06fa: Unknown result type (might be due to invalid IL or missing references)
			//IL_06ff: Unknown result type (might be due to invalid IL or missing references)
			//IL_0713: Expected O, but got Unknown
			//IL_072a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0731: Expected O, but got Unknown
			//IL_092c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0933: Expected O, but got Unknown
			//IL_0362: Unknown result type (might be due to invalid IL or missing references)
			//IL_0367: Unknown result type (might be due to invalid IL or missing references)
			//IL_0373: Unknown result type (might be due to invalid IL or missing references)
			//IL_037f: Unknown result type (might be due to invalid IL or missing references)
			//IL_038b: Unknown result type (might be due to invalid IL or missing references)
			//IL_09d9: Unknown result type (might be due to invalid IL or missing references)
			//IL_09de: Unknown result type (might be due to invalid IL or missing references)
			//IL_09eb: Unknown result type (might be due to invalid IL or missing references)
			//IL_09fe: Expected O, but got Unknown
			//IL_0a9a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0a9f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0aac: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ab9: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ac9: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ad5: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ae1: Unknown result type (might be due to invalid IL or missing references)
			//IL_0aed: Unknown result type (might be due to invalid IL or missing references)
			//IL_0af9: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b05: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b11: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b1d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b29: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b35: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b41: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b4d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b59: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b65: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b71: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b7f: Expected O, but got Unknown
			//IL_0b89: Unknown result type (might be due to invalid IL or missing references)
			//IL_0b8e: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ba7: Unknown result type (might be due to invalid IL or missing references)
			//IL_0bb3: Unknown result type (might be due to invalid IL or missing references)
			//IL_060f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0614: Unknown result type (might be due to invalid IL or missing references)
			//IL_0628: Expected O, but got Unknown
			//IL_04f3: Unknown result type (might be due to invalid IL or missing references)
			//IL_04f8: Unknown result type (might be due to invalid IL or missing references)
			//IL_050c: Expected O, but got Unknown
			//IL_03b0: Unknown result type (might be due to invalid IL or missing references)
			//IL_0bc7: Unknown result type (might be due to invalid IL or missing references)
			//IL_0bd5: Expected O, but got Unknown
			//IL_0bda: Unknown result type (might be due to invalid IL or missing references)
			//IL_0bdf: Unknown result type (might be due to invalid IL or missing references)
			//IL_0bf3: Expected O, but got Unknown
			//IL_0646: Unknown result type (might be due to invalid IL or missing references)
			//IL_064b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0659: Expected O, but got Unknown
			//IL_052a: Unknown result type (might be due to invalid IL or missing references)
			//IL_052f: Unknown result type (might be due to invalid IL or missing references)
			//IL_053d: Expected O, but got Unknown
			//IL_03d7: Expected O, but got Unknown
			//IL_0c12: Unknown result type (might be due to invalid IL or missing references)
			//IL_0c17: Unknown result type (might be due to invalid IL or missing references)
			//IL_0c25: Expected O, but got Unknown
			//IL_0c82: Unknown result type (might be due to invalid IL or missing references)
			//IL_0f15: Unknown result type (might be due to invalid IL or missing references)
			//IL_0f1a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0f2e: Expected O, but got Unknown
			//IL_07e2: Unknown result type (might be due to invalid IL or missing references)
			//IL_07e7: Unknown result type (might be due to invalid IL or missing references)
			//IL_07f5: Expected O, but got Unknown
			//IL_0d45: Unknown result type (might be due to invalid IL or missing references)
			//IL_0c9f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ca4: Unknown result type (might be due to invalid IL or missing references)
			//IL_0cc1: Expected O, but got Unknown
			//IL_1098: Unknown result type (might be due to invalid IL or missing references)
			//IL_109d: Unknown result type (might be due to invalid IL or missing references)
			//IL_10b1: Expected O, but got Unknown
			//IL_0e08: Unknown result type (might be due to invalid IL or missing references)
			//IL_0d62: Unknown result type (might be due to invalid IL or missing references)
			//IL_0d67: Unknown result type (might be due to invalid IL or missing references)
			//IL_0d84: Expected O, but got Unknown
			//IL_121a: Unknown result type (might be due to invalid IL or missing references)
			//IL_121f: Unknown result type (might be due to invalid IL or missing references)
			//IL_122d: Expected O, but got Unknown
			//IL_1237: Unknown result type (might be due to invalid IL or missing references)
			//IL_123c: Unknown result type (might be due to invalid IL or missing references)
			//IL_124a: Expected O, but got Unknown
			//IL_08ad: Unknown result type (might be due to invalid IL or missing references)
			//IL_08b2: Unknown result type (might be due to invalid IL or missing references)
			//IL_08c0: Expected O, but got Unknown
			//IL_0e25: Unknown result type (might be due to invalid IL or missing references)
			//IL_0e2a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0e47: Expected O, but got Unknown
			//IL_0cd0: Unknown result type (might be due to invalid IL or missing references)
			//IL_0cd5: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ce3: Expected O, but got Unknown
			//IL_0d0a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0d0f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0d10: Unknown result type (might be due to invalid IL or missing references)
			//IL_0d20: Expected O, but got Unknown
			//IL_126e: Unknown result type (might be due to invalid IL or missing references)
			//IL_1273: Unknown result type (might be due to invalid IL or missing references)
			//IL_1287: Expected O, but got Unknown
			//IL_0d93: Unknown result type (might be due to invalid IL or missing references)
			//IL_0d98: Unknown result type (might be due to invalid IL or missing references)
			//IL_0da6: Expected O, but got Unknown
			//IL_0dcd: Unknown result type (might be due to invalid IL or missing references)
			//IL_0dd2: Unknown result type (might be due to invalid IL or missing references)
			//IL_0dd3: Unknown result type (might be due to invalid IL or missing references)
			//IL_0de3: Expected O, but got Unknown
			//IL_1400: Unknown result type (might be due to invalid IL or missing references)
			//IL_1405: Unknown result type (might be due to invalid IL or missing references)
			//IL_1412: Unknown result type (might be due to invalid IL or missing references)
			//IL_141e: Unknown result type (might be due to invalid IL or missing references)
			//IL_142a: Unknown result type (might be due to invalid IL or missing references)
			//IL_1436: Unknown result type (might be due to invalid IL or missing references)
			//IL_1442: Unknown result type (might be due to invalid IL or missing references)
			//IL_144f: Expected O, but got Unknown
			//IL_130e: Unknown result type (might be due to invalid IL or missing references)
			//IL_1313: Unknown result type (might be due to invalid IL or missing references)
			//IL_1327: Expected O, but got Unknown
			//IL_0f59: Unknown result type (might be due to invalid IL or missing references)
			//IL_0f5e: Unknown result type (might be due to invalid IL or missing references)
			//IL_0f6c: Expected O, but got Unknown
			//IL_0e56: Unknown result type (might be due to invalid IL or missing references)
			//IL_0e5b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0e69: Expected O, but got Unknown
			//IL_0e90: Unknown result type (might be due to invalid IL or missing references)
			//IL_0e95: Unknown result type (might be due to invalid IL or missing references)
			//IL_0e96: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ea6: Expected O, but got Unknown
			//IL_10dc: Unknown result type (might be due to invalid IL or missing references)
			//IL_10e1: Unknown result type (might be due to invalid IL or missing references)
			//IL_10ef: Expected O, but got Unknown
			//IL_0fd9: Unknown result type (might be due to invalid IL or missing references)
			//IL_0fde: Unknown result type (might be due to invalid IL or missing references)
			//IL_0fed: Expected O, but got Unknown
			//IL_115c: Unknown result type (might be due to invalid IL or missing references)
			//IL_1161: Unknown result type (might be due to invalid IL or missing references)
			//IL_1170: Expected O, but got Unknown
			//IL_12b2: Unknown result type (might be due to invalid IL or missing references)
			//IL_12b7: Unknown result type (might be due to invalid IL or missing references)
			//IL_12c4: Unknown result type (might be due to invalid IL or missing references)
			//IL_12d1: Expected O, but got Unknown
			//IL_0ff2: Unknown result type (might be due to invalid IL or missing references)
			//IL_0ff9: Expected O, but got Unknown
			//IL_1003: Unknown result type (might be due to invalid IL or missing references)
			//IL_1008: Unknown result type (might be due to invalid IL or missing references)
			//IL_1016: Expected O, but got Unknown
			//IL_103b: Unknown result type (might be due to invalid IL or missing references)
			//IL_1040: Unknown result type (might be due to invalid IL or missing references)
			//IL_1041: Unknown result type (might be due to invalid IL or missing references)
			//IL_1052: Expected O, but got Unknown
			//IL_105c: Unknown result type (might be due to invalid IL or missing references)
			//IL_1062: Expected O, but got Unknown
			//IL_1352: Unknown result type (might be due to invalid IL or missing references)
			//IL_1368: Unknown result type (might be due to invalid IL or missing references)
			//IL_136d: Unknown result type (might be due to invalid IL or missing references)
			//IL_138b: Unknown result type (might be due to invalid IL or missing references)
			//IL_1398: Unknown result type (might be due to invalid IL or missing references)
			//IL_139b: Unknown result type (might be due to invalid IL or missing references)
			//IL_13aa: Unknown result type (might be due to invalid IL or missing references)
			//IL_13b6: Unknown result type (might be due to invalid IL or missing references)
			//IL_13c3: Expected O, but got Unknown
			//IL_1175: Unknown result type (might be due to invalid IL or missing references)
			//IL_117c: Expected O, but got Unknown
			//IL_1186: Unknown result type (might be due to invalid IL or missing references)
			//IL_118b: Unknown result type (might be due to invalid IL or missing references)
			//IL_1199: Expected O, but got Unknown
			//IL_11be: Unknown result type (might be due to invalid IL or missing references)
			//IL_11c3: Unknown result type (might be due to invalid IL or missing references)
			//IL_11c4: Unknown result type (might be due to invalid IL or missing references)
			//IL_11d5: Expected O, but got Unknown
			//IL_11df: Unknown result type (might be due to invalid IL or missing references)
			//IL_11e5: Expected O, but got Unknown
			uint num = 1u;
			List<PivotTableCacheDefinitionPart> list = ((OpenXmlPartContainer)workbookPart).GetPartsOfType<PivotTableCacheDefinitionPart>().ToList();
			if (list.Any())
			{
				foreach (PivotTableCacheDefinitionPart item3 in list)
				{
					Match match = Regex.Match(((OpenXmlPart)item3).Uri.ToString(), "pivotCacheDefinition(\\d+)\\.xml");
					if (match.Success && uint.TryParse(match.Groups[1].Value, out var result))
					{
						num = Math.Max(num, result + 1);
					}
				}
			}
			string text = $"rIdPivotCache{num}";
			PivotTableCacheDefinitionPart val = ((OpenXmlPartContainer)workbookPart).AddNewPart<PivotTableCacheDefinitionPart>(text);
			PivotCacheDefinition val2 = new PivotCacheDefinition
			{
				SaveData = BooleanValue.op_Implicit(true),
				RefreshOnLoad = BooleanValue.op_Implicit(true),
				BackgroundQuery = BooleanValue.op_Implicit(false),
				CreatedVersion = ByteValue.op_Implicit((byte)6),
				RefreshedVersion = ByteValue.op_Implicit((byte)6),
				MinRefreshableVersion = ByteValue.op_Implicit((byte)3),
				RecordCount = UInt32Value.op_Implicit((uint)dataRows.Count)
			};
			CacheSource val3 = new CacheSource
			{
				Type = EnumValue<SourceValues>.op_Implicit(SourceValues.Worksheet)
			};
			((OpenXmlElement)val3).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new WorksheetSource
			{
				Reference = StringValue.op_Implicit(sourceRef),
				Sheet = StringValue.op_Implicit(sourceSheet)
			} });
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val3 });
			Dictionary<string, int> dictionary = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
			for (int i = 0; i < headers.Count; i++)
			{
				dictionary[headers[i]] = i;
			}
			CacheFields val4 = new CacheFields
			{
				Count = UInt32Value.op_Implicit((uint)headers.Count)
			};
			Dictionary<int, List<string>> dictionary2 = new Dictionary<int, List<string>>();
			HashSet<int> hashSet = new HashSet<int>();
			foreach (string rowField in rowFields)
			{
				if (dictionary.TryGetValue(rowField, out var value))
				{
					hashSet.Add(value);
				}
			}
			foreach (string colField in colFields)
			{
				if (dictionary.TryGetValue(colField, out var value2))
				{
					hashSet.Add(value2);
				}
			}
			foreach (string filterField in filterFields)
			{
				if (dictionary.TryGetValue(filterField, out var value3))
				{
					hashSet.Add(value3);
				}
			}
			for (int j = 0; j < headers.Count; j++)
			{
				CacheField val5 = new CacheField
				{
					Name = StringValue.op_Implicit(headers[j]),
					NumberFormatId = UInt32Value.op_Implicit(0u)
				};
				bool flag = hashSet.Contains(j);
				if (dataTypes[j] == CellDataType.Number && !flag)
				{
					double num2 = double.MaxValue;
					double num3 = double.MinValue;
					foreach (List<object> dataRow in dataRows)
					{
						if (j < dataRow.Count && dataRow[j] is double val6)
						{
							num2 = Math.Min(num2, val6);
							num3 = Math.Max(num3, val6);
						}
					}
					SharedItems val7 = new SharedItems
					{
						ContainsSemiMixedTypes = BooleanValue.op_Implicit(false),
						ContainsString = BooleanValue.op_Implicit(false),
						ContainsNumber = BooleanValue.op_Implicit(true),
						MinValue = DoubleValue.op_Implicit((num2 == double.MaxValue) ? 0.0 : num2),
						MaxValue = DoubleValue.op_Implicit((num3 == double.MinValue) ? 0.0 : num3)
					};
					((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val7 });
				}
				else if (dataTypes[j] == CellDataType.Number && flag)
				{
					HashSet<string> hashSet2 = new HashSet<string>();
					foreach (List<object> dataRow2 in dataRows)
					{
						if (j < dataRow2.Count)
						{
							object obj = dataRow2[j];
							string text2 = "";
							text2 = ((!(obj is double num4)) ? ((!(obj is int num5)) ? (obj?.ToString() ?? "") : num5.ToString()) : ((int)num4).ToString());
							hashSet2.Add(text2);
						}
					}
					List<string> list2 = (dictionary2[j] = hashSet2.OrderBy((string s) => s).ToList());
					SharedItems val8 = new SharedItems
					{
						Count = UInt32Value.op_Implicit((uint)list2.Count)
					};
					foreach (string item4 in list2)
					{
						((OpenXmlElement)val8).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new StringItem
						{
							Val = StringValue.op_Implicit(item4)
						} });
					}
					((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val8 });
				}
				else
				{
					HashSet<string> hashSet3 = new HashSet<string>();
					foreach (List<object> dataRow3 in dataRows)
					{
						if (j < dataRow3.Count)
						{
							hashSet3.Add(dataRow3[j]?.ToString() ?? "");
						}
					}
					List<string> list4 = (dictionary2[j] = hashSet3.OrderBy((string s) => s).ToList());
					SharedItems val9 = new SharedItems
					{
						Count = UInt32Value.op_Implicit((uint)list4.Count)
					};
					foreach (string item5 in list4)
					{
						((OpenXmlElement)val9).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new StringItem
						{
							Val = StringValue.op_Implicit(item5)
						} });
					}
					((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val9 });
				}
				((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val5 });
			}
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val4 });
			val.PivotCacheDefinition = val2;
			string text3 = $"rIdPivotCacheRecords{num}";
			PivotTableCacheRecordsPart val10 = ((OpenXmlPartContainer)val).AddNewPart<PivotTableCacheRecordsPart>(text3);
			PivotCacheRecords val11 = new PivotCacheRecords
			{
				Count = UInt32Value.op_Implicit((uint)dataRows.Count)
			};
			foreach (List<object> dataRow4 in dataRows)
			{
				PivotCacheRecord val12 = new PivotCacheRecord();
				for (int num6 = 0; num6 < headers.Count && num6 < dataRow4.Count; num6++)
				{
					bool flag2 = dataTypes[num6] == CellDataType.Number && hashSet.Contains(num6);
					if (dataTypes[num6] == CellDataType.Number && !flag2)
					{
						double result2 = 0.0;
						if (dataRow4[num6] is double num7)
						{
							result2 = num7;
						}
						else if (dataRow4[num6] is int num8)
						{
							result2 = num8;
						}
						else
						{
							double.TryParse(dataRow4[num6]?.ToString(), out result2);
						}
						((OpenXmlElement)val12).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NumberItem
						{
							Val = DoubleValue.op_Implicit(result2)
						} });
					}
					else
					{
						string text4 = "";
						text4 = ((!(dataRow4[num6] is double num9)) ? ((!(dataRow4[num6] is int num10)) ? (dataRow4[num6]?.ToString() ?? "") : num10.ToString()) : ((int)num9).ToString());
						int num11 = (dictionary2.ContainsKey(num6) ? dictionary2[num6].IndexOf(text4) : 0);
						if (num11 < 0)
						{
							num11 = 0;
						}
						((OpenXmlElement)val12).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new FieldItem
						{
							Val = UInt32Value.op_Implicit((uint)num11)
						} });
					}
				}
				((OpenXmlElement)val11).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val12 });
			}
			val10.PivotCacheRecords = val11;
			PivotCaches val13 = ((OpenXmlElement)workbookPart.Workbook).GetFirstChild<PivotCaches>();
			if (val13 == null)
			{
				val13 = new PivotCaches();
				CalculationProperties firstChild = ((OpenXmlElement)workbookPart.Workbook).GetFirstChild<CalculationProperties>();
				Sheets firstChild2 = ((OpenXmlElement)workbookPart.Workbook).GetFirstChild<Sheets>();
				if (firstChild != null)
				{
					((OpenXmlCompositeElement)workbookPart.Workbook).InsertAfter<PivotCaches>(val13, (OpenXmlElement)(object)firstChild);
				}
				else if (firstChild2 != null)
				{
					((OpenXmlCompositeElement)workbookPart.Workbook).InsertAfter<PivotCaches>(val13, (OpenXmlElement)(object)firstChild2);
				}
				else
				{
					((OpenXmlElement)workbookPart.Workbook).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val13 });
				}
			}
			uint num12 = 1u;
			if (((OpenXmlElement)val13).Elements<PivotCache>().Any())
			{
				num12 = ((OpenXmlElement)val13).Elements<PivotCache>().Max((PivotCache p) => ((OpenXmlSimpleValue<uint>)(object)p.CacheId)?.Value ?? 0) + 1;
			}
			((OpenXmlElement)val13).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new PivotCache
			{
				CacheId = UInt32Value.op_Implicit(num12),
				Id = StringValue.op_Implicit(((OpenXmlPartContainer)workbookPart).GetIdOfPart((OpenXmlPart)(object)val))
			} });
			PivotTablePart val14 = ((OpenXmlPartContainer)pivotSheetPart).AddNewPart<PivotTablePart>();
			((OpenXmlPartContainer)val14).AddPart<PivotTableCacheDefinitionPart>(val);
			(int Col, int Row) tuple = ParseCellReference(pivotCell);
			int item = tuple.Col;
			int item2 = tuple.Row;
			int count = rowFields.Count;
			int count2 = colFields.Count;
			int count3 = valueFields.Count;
			int num13 = Math.Min(50, dataRows.Count + 5);
			int num14 = count + Math.Max(1, count2) * count3 + 2;
			string text5 = $"{IndexToColumn(item + num14 - 1)}{item2 + num13}";
			PivotTableDefinition val15 = new PivotTableDefinition
			{
				Name = StringValue.op_Implicit(pivotName),
				CacheId = UInt32Value.op_Implicit(num12),
				DataCaption = StringValue.op_Implicit("Values"),
				UpdatedVersion = ByteValue.op_Implicit((byte)6),
				MinRefreshableVersion = ByteValue.op_Implicit((byte)3),
				UseAutoFormatting = BooleanValue.op_Implicit(true),
				ItemPrintTitles = BooleanValue.op_Implicit(true),
				CreatedVersion = ByteValue.op_Implicit((byte)6),
				Indent = UInt32Value.op_Implicit(0u),
				Outline = BooleanValue.op_Implicit(true),
				OutlineData = BooleanValue.op_Implicit(true),
				MultipleFieldFilters = BooleanValue.op_Implicit(false),
				ApplyNumberFormats = BooleanValue.op_Implicit(false),
				ApplyBorderFormats = BooleanValue.op_Implicit(false),
				ApplyFontFormats = BooleanValue.op_Implicit(false),
				ApplyPatternFormats = BooleanValue.op_Implicit(false),
				ApplyAlignmentFormats = BooleanValue.op_Implicit(false),
				ApplyWidthHeightFormats = BooleanValue.op_Implicit(true)
			};
			((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Location
			{
				Reference = StringValue.op_Implicit(pivotCell + ":" + text5),
				FirstHeaderRow = UInt32Value.op_Implicit(1u),
				FirstDataRow = UInt32Value.op_Implicit((count2 <= 0) ? 1u : 2u),
				FirstDataColumn = UInt32Value.op_Implicit((uint)count)
			} });
			PivotFields val16 = new PivotFields
			{
				Count = UInt32Value.op_Implicit((uint)headers.Count)
			};
			for (int num15 = 0; num15 < headers.Count; num15++)
			{
				string fieldName = headers[num15];
				PivotField val17 = new PivotField
				{
					ShowAll = BooleanValue.op_Implicit(false)
				};
				bool num16 = rowFields.Any((string f) => f.Equals(fieldName, StringComparison.OrdinalIgnoreCase));
				bool flag3 = colFields.Any((string f) => f.Equals(fieldName, StringComparison.OrdinalIgnoreCase));
				bool flag4 = valueFields.Any<(string, DataConsolidateFunctionValues)>(((string Field, DataConsolidateFunctionValues Function) f) => f.Field.Equals(fieldName, StringComparison.OrdinalIgnoreCase));
				bool flag5 = filterFields.Any((string f) => f.Equals(fieldName, StringComparison.OrdinalIgnoreCase));
				if (num16)
				{
					val17.Axis = EnumValue<PivotTableAxisValues>.op_Implicit(PivotTableAxisValues.AxisRow);
					if (dictionary2.ContainsKey(num15))
					{
						Items val18 = new Items
						{
							Count = UInt32Value.op_Implicit((uint)(dictionary2[num15].Count + 1))
						};
						for (int num17 = 0; num17 < dictionary2[num15].Count; num17++)
						{
							((OpenXmlElement)val18).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Item
							{
								Index = UInt32Value.op_Implicit((uint)num17)
							} });
						}
						((OpenXmlElement)val18).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Item
						{
							ItemType = EnumValue<ItemValues>.op_Implicit(ItemValues.Default)
						} });
						((OpenXmlElement)val17).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val18 });
					}
				}
				else if (flag3)
				{
					val17.Axis = EnumValue<PivotTableAxisValues>.op_Implicit(PivotTableAxisValues.AxisColumn);
					if (dictionary2.ContainsKey(num15))
					{
						Items val19 = new Items
						{
							Count = UInt32Value.op_Implicit((uint)(dictionary2[num15].Count + 1))
						};
						for (int num18 = 0; num18 < dictionary2[num15].Count; num18++)
						{
							((OpenXmlElement)val19).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Item
							{
								Index = UInt32Value.op_Implicit((uint)num18)
							} });
						}
						((OpenXmlElement)val19).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Item
						{
							ItemType = EnumValue<ItemValues>.op_Implicit(ItemValues.Default)
						} });
						((OpenXmlElement)val17).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val19 });
					}
				}
				else if (flag5)
				{
					val17.Axis = EnumValue<PivotTableAxisValues>.op_Implicit(PivotTableAxisValues.AxisPage);
					if (dictionary2.ContainsKey(num15))
					{
						Items val20 = new Items
						{
							Count = UInt32Value.op_Implicit((uint)(dictionary2[num15].Count + 1))
						};
						for (int num19 = 0; num19 < dictionary2[num15].Count; num19++)
						{
							((OpenXmlElement)val20).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Item
							{
								Index = UInt32Value.op_Implicit((uint)num19)
							} });
						}
						((OpenXmlElement)val20).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Item
						{
							ItemType = EnumValue<ItemValues>.op_Implicit(ItemValues.Default)
						} });
						((OpenXmlElement)val17).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val20 });
					}
				}
				else if (flag4)
				{
					val17.DataField = BooleanValue.op_Implicit(true);
				}
				((OpenXmlElement)val16).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val17 });
			}
			((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val16 });
			if (rowFields.Count > 0)
			{
				RowFields val21 = new RowFields
				{
					Count = UInt32Value.op_Implicit((uint)rowFields.Count)
				};
				foreach (string rowField2 in rowFields)
				{
					if (dictionary.TryGetValue(rowField2, out var value4))
					{
						((OpenXmlElement)val21).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Field
						{
							Index = Int32Value.op_Implicit(value4)
						} });
					}
				}
				((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val21 });
				int num20 = 1;
				if (rowFields.Count > 0 && dictionary.TryGetValue(rowFields[0], out var value5) && dictionary2.ContainsKey(value5))
				{
					num20 = dictionary2[value5].Count + 1;
				}
				RowItems val22 = new RowItems
				{
					Count = UInt32Value.op_Implicit((uint)num20)
				};
				for (int num21 = 0; num21 < num20 - 1; num21++)
				{
					RowItem val23 = new RowItem();
					((OpenXmlElement)val23).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MemberPropertyIndex
					{
						Val = Int32Value.op_Implicit(num21)
					} });
					((OpenXmlElement)val22).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val23 });
				}
				RowItem val24 = new RowItem
				{
					ItemType = EnumValue<ItemValues>.op_Implicit(ItemValues.Grand)
				};
				((OpenXmlElement)val24).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MemberPropertyIndex() });
				((OpenXmlElement)val22).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val24 });
				((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val22 });
			}
			if (colFields.Count > 0)
			{
				ColumnFields val25 = new ColumnFields
				{
					Count = UInt32Value.op_Implicit((uint)colFields.Count)
				};
				foreach (string colField2 in colFields)
				{
					if (dictionary.TryGetValue(colField2, out var value6))
					{
						((OpenXmlElement)val25).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Field
						{
							Index = Int32Value.op_Implicit(value6)
						} });
					}
				}
				((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val25 });
				int num22 = 1;
				if (colFields.Count > 0 && dictionary.TryGetValue(colFields[0], out var value7) && dictionary2.ContainsKey(value7))
				{
					num22 = dictionary2[value7].Count + 1;
				}
				ColumnItems val26 = new ColumnItems
				{
					Count = UInt32Value.op_Implicit((uint)num22)
				};
				for (int num23 = 0; num23 < num22 - 1; num23++)
				{
					RowItem val27 = new RowItem();
					((OpenXmlElement)val27).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MemberPropertyIndex
					{
						Val = Int32Value.op_Implicit(num23)
					} });
					((OpenXmlElement)val26).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val27 });
				}
				RowItem val28 = new RowItem
				{
					ItemType = EnumValue<ItemValues>.op_Implicit(ItemValues.Grand)
				};
				((OpenXmlElement)val28).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MemberPropertyIndex() });
				((OpenXmlElement)val26).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val28 });
				((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val26 });
			}
			else if (valueFields.Count > 1)
			{
				ColumnFields val29 = new ColumnFields
				{
					Count = UInt32Value.op_Implicit(1u)
				};
				((OpenXmlElement)val29).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Field
				{
					Index = Int32Value.op_Implicit(-2)
				} });
				((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val29 });
			}
			if (filterFields.Count > 0)
			{
				PageFields val30 = new PageFields
				{
					Count = UInt32Value.op_Implicit((uint)filterFields.Count)
				};
				foreach (string filterField2 in filterFields)
				{
					if (dictionary.TryGetValue(filterField2, out var value8))
					{
						((OpenXmlElement)val30).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new PageField
						{
							Field = Int32Value.op_Implicit(value8),
							Hierarchy = Int32Value.op_Implicit(-1)
						} });
					}
				}
				((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val30 });
			}
			if (valueFields.Count > 0)
			{
				DataFields val31 = new DataFields
				{
					Count = UInt32Value.op_Implicit((uint)valueFields.Count)
				};
				foreach (var valueField in valueFields)
				{
					if (dictionary.TryGetValue(valueField.Field, out var value9))
					{
						string functionName = GetFunctionName(valueField.Function);
						((OpenXmlElement)val31).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new DataField
						{
							Name = StringValue.op_Implicit(functionName + " of " + valueField.Field),
							Field = UInt32Value.op_Implicit((uint)value9),
							Subtotal = EnumValue<DataConsolidateFunctionValues>.op_Implicit(valueField.Function),
							BaseField = Int32Value.op_Implicit(0),
							BaseItem = UInt32Value.op_Implicit(0u)
						} });
					}
				}
				((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val31 });
			}
			((OpenXmlElement)val15).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new PivotTableStyle
			{
				Name = StringValue.op_Implicit(builtInStyleName),
				ShowRowHeaders = BooleanValue.op_Implicit(true),
				ShowColumnHeaders = BooleanValue.op_Implicit(true),
				ShowRowStripes = BooleanValue.op_Implicit(true),
				ShowColumnStripes = BooleanValue.op_Implicit(false),
				ShowLastColumn = BooleanValue.op_Implicit(true)
			} });
			val14.PivotTableDefinition = val15;
			CreateChart(pivotSheetPart, pivotCell, rowFields, valueFields, dictionary2, dictionary, dataRows, dataTypes, chartType);
		}

		private static void CreateChart(WorksheetPart pivotSheetPart, string pivotCell, List<string> rowFields, List<(string Field, DataConsolidateFunctionValues Function)> valueFields, Dictionary<int, List<string>> uniqueValues, Dictionary<string, int> fieldIndexMap, List<List<object>> dataRows, List<CellDataType> dataTypes, string chartType)
		{
			//IL_0010: Unknown result type (might be due to invalid IL or missing references)
			//IL_001a: Expected O, but got Unknown
			//IL_001a: Unknown result type (might be due to invalid IL or missing references)
			//IL_001f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0033: Expected O, but got Unknown
			//IL_0097: Unknown result type (might be due to invalid IL or missing references)
			//IL_009c: Unknown result type (might be due to invalid IL or missing references)
			//IL_009d: Unknown result type (might be due to invalid IL or missing references)
			//IL_00ae: Expected O, but got Unknown
			//IL_00c7: Unknown result type (might be due to invalid IL or missing references)
			//IL_00cd: Expected O, but got Unknown
			//IL_00d4: Unknown result type (might be due to invalid IL or missing references)
			//IL_00da: Expected O, but got Unknown
			//IL_00e9: Unknown result type (might be due to invalid IL or missing references)
			//IL_00ef: Expected O, but got Unknown
			//IL_00f6: Unknown result type (might be due to invalid IL or missing references)
			//IL_00fc: Expected O, but got Unknown
			//IL_00fc: Unknown result type (might be due to invalid IL or missing references)
			//IL_0102: Expected O, but got Unknown
			//IL_0120: Unknown result type (might be due to invalid IL or missing references)
			//IL_0126: Expected O, but got Unknown
			//IL_012d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0133: Expected O, but got Unknown
			//IL_0142: Unknown result type (might be due to invalid IL or missing references)
			//IL_0148: Expected O, but got Unknown
			//IL_014f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0155: Expected O, but got Unknown
			//IL_0155: Unknown result type (might be due to invalid IL or missing references)
			//IL_015b: Expected O, but got Unknown
			//IL_0160: Unknown result type (might be due to invalid IL or missing references)
			//IL_0167: Expected O, but got Unknown
			//IL_0167: Unknown result type (might be due to invalid IL or missing references)
			//IL_016e: Expected O, but got Unknown
			//IL_0178: Unknown result type (might be due to invalid IL or missing references)
			//IL_017d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0189: Unknown result type (might be due to invalid IL or missing references)
			//IL_019a: Expected O, but got Unknown
			//IL_01a9: Unknown result type (might be due to invalid IL or missing references)
			//IL_01af: Expected O, but got Unknown
			//IL_01d8: Unknown result type (might be due to invalid IL or missing references)
			//IL_01dd: Unknown result type (might be due to invalid IL or missing references)
			//IL_01ea: Unknown result type (might be due to invalid IL or missing references)
			//IL_01f8: Expected O, but got Unknown
			//IL_01fa: Unknown result type (might be due to invalid IL or missing references)
			//IL_01ff: Unknown result type (might be due to invalid IL or missing references)
			//IL_020c: Unknown result type (might be due to invalid IL or missing references)
			//IL_021a: Expected O, but got Unknown
			//IL_021a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0220: Expected O, but got Unknown
			//IL_0225: Unknown result type (might be due to invalid IL or missing references)
			//IL_022c: Expected O, but got Unknown
			//IL_022c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0231: Unknown result type (might be due to invalid IL or missing references)
			//IL_0243: Expected O, but got Unknown
			//IL_0243: Unknown result type (might be due to invalid IL or missing references)
			//IL_0248: Unknown result type (might be due to invalid IL or missing references)
			//IL_025c: Expected O, but got Unknown
			//IL_02ae: Unknown result type (might be due to invalid IL or missing references)
			//IL_02b4: Expected O, but got Unknown
			DrawingsPart val;
			if (pivotSheetPart.DrawingsPart == null)
			{
				val = ((OpenXmlPartContainer)pivotSheetPart).AddNewPart<DrawingsPart>();
				val.WorksheetDrawing = new WorksheetDrawing();
				Drawing val2 = new Drawing
				{
					Id = StringValue.op_Implicit(((OpenXmlPartContainer)pivotSheetPart).GetIdOfPart((OpenXmlPart)(object)val))
				};
				((OpenXmlElement)pivotSheetPart.Worksheet).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val2 });
			}
			else
			{
				val = pivotSheetPart.DrawingsPart;
			}
			ChartPart val3 = ((OpenXmlPartContainer)val).AddNewPart<ChartPart>();
			(int Col, int Row) tuple = ParseCellReference(pivotCell);
			int item = tuple.Col;
			int item2 = tuple.Row;
			int num = item + 5;
			int num2 = item2;
			int num3 = num + 8;
			int num4 = num2 + 15;
			GenerateChartContent(val3, rowFields, valueFields, uniqueValues, fieldIndexMap, dataRows, dataTypes, chartType);
			WorksheetDrawing worksheetDrawing = val.WorksheetDrawing;
			TwoCellAnchor val4 = new TwoCellAnchor
			{
				EditAs = EnumValue<EditAsValues>.op_Implicit(EditAsValues.OneCell)
			};
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new FromMarker((OpenXmlElement[])(object)new OpenXmlElement[4]
			{
				(OpenXmlElement)new ColumnId(num.ToString()),
				(OpenXmlElement)new ColumnOffset("0"),
				(OpenXmlElement)new RowId((num2 - 1).ToString()),
				(OpenXmlElement)new RowOffset("0")
			}) });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ToMarker((OpenXmlElement[])(object)new OpenXmlElement[4]
			{
				(OpenXmlElement)new ColumnId(num3.ToString()),
				(OpenXmlElement)new ColumnOffset("0"),
				(OpenXmlElement)new RowId((num4 - 1).ToString()),
				(OpenXmlElement)new RowOffset("0")
			}) });
			GraphicFrame val5 = new GraphicFrame();
			NonVisualGraphicFrameProperties val6 = new NonVisualGraphicFrameProperties();
			((OpenXmlElement)val6).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NonVisualDrawingProperties
			{
				Id = UInt32Value.op_Implicit(2u),
				Name = StringValue.op_Implicit("PivotChart 1")
			} });
			((OpenXmlElement)val6).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NonVisualGraphicFrameDrawingProperties() });
			((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val6 });
			((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Transform((OpenXmlElement[])(object)new OpenXmlElement[2]
			{
				(OpenXmlElement)new Offset
				{
					X = Int64Value.op_Implicit(0L),
					Y = Int64Value.op_Implicit(0L)
				},
				(OpenXmlElement)new Extents
				{
					Cx = Int64Value.op_Implicit(0L),
					Cy = Int64Value.op_Implicit(0L)
				}
			}) });
			Graphic val7 = new Graphic();
			GraphicData val8 = new GraphicData
			{
				Uri = StringValue.op_Implicit("http://schemas.openxmlformats.org/drawingml/2006/chart")
			};
			ChartReference val9 = new ChartReference
			{
				Id = StringValue.op_Implicit(((OpenXmlPartContainer)val).GetIdOfPart((OpenXmlPart)(object)val3))
			};
			((OpenXmlElement)val8).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val9 });
			((OpenXmlElement)val7).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val8 });
			((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val7 });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val5 });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ClientData() });
			((OpenXmlElement)worksheetDrawing).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val4 });
		}

		private static void GenerateChartContent(ChartPart chartPart, List<string> rowFields, List<(string Field, DataConsolidateFunctionValues Function)> valueFields, Dictionary<int, List<string>> uniqueValues, Dictionary<string, int> fieldIndexMap, List<List<object>> dataRows, List<CellDataType> dataTypes, string chartType)
		{
			//IL_02be: Unknown result type (might be due to invalid IL or missing references)
			//IL_02c4: Expected O, but got Unknown
			//IL_02e4: Unknown result type (might be due to invalid IL or missing references)
			//IL_02eb: Expected O, but got Unknown
			//IL_02f5: Unknown result type (might be due to invalid IL or missing references)
			//IL_02fa: Unknown result type (might be due to invalid IL or missing references)
			//IL_0307: Expected O, but got Unknown
			//IL_030c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0313: Expected O, but got Unknown
			//IL_031d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0323: Expected O, but got Unknown
			//IL_0378: Unknown result type (might be due to invalid IL or missing references)
			//IL_037f: Expected O, but got Unknown
			//IL_0389: Unknown result type (might be due to invalid IL or missing references)
			//IL_038e: Unknown result type (might be due to invalid IL or missing references)
			//IL_038f: Unknown result type (might be due to invalid IL or missing references)
			//IL_039f: Expected O, but got Unknown
			//IL_03ae: Unknown result type (might be due to invalid IL or missing references)
			//IL_03b3: Unknown result type (might be due to invalid IL or missing references)
			//IL_03c0: Expected O, but got Unknown
			//IL_03e1: Unknown result type (might be due to invalid IL or missing references)
			//IL_03e6: Unknown result type (might be due to invalid IL or missing references)
			//IL_03f3: Expected O, but got Unknown
			//IL_0402: Unknown result type (might be due to invalid IL or missing references)
			//IL_0407: Unknown result type (might be due to invalid IL or missing references)
			//IL_0408: Unknown result type (might be due to invalid IL or missing references)
			//IL_0418: Expected O, but got Unknown
			//IL_042e: Unknown result type (might be due to invalid IL or missing references)
			//IL_0435: Expected O, but got Unknown
			//IL_043f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0445: Expected O, but got Unknown
			//IL_0454: Unknown result type (might be due to invalid IL or missing references)
			//IL_0459: Unknown result type (might be due to invalid IL or missing references)
			//IL_046d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0481: Unknown result type (might be due to invalid IL or missing references)
			//IL_0495: Unknown result type (might be due to invalid IL or missing references)
			//IL_04a9: Unknown result type (might be due to invalid IL or missing references)
			//IL_04bd: Unknown result type (might be due to invalid IL or missing references)
			//IL_04d2: Expected O, but got Unknown
			//IL_04e1: Unknown result type (might be due to invalid IL or missing references)
			//IL_04e7: Expected O, but got Unknown
			//IL_0132: Unknown result type (might be due to invalid IL or missing references)
			//IL_0137: Unknown result type (might be due to invalid IL or missing references)
			//IL_0145: Unknown result type (might be due to invalid IL or missing references)
			//IL_014a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0180: Unknown result type (might be due to invalid IL or missing references)
			//IL_0185: Unknown result type (might be due to invalid IL or missing references)
			//IL_01c2: Unknown result type (might be due to invalid IL or missing references)
			//IL_01c7: Unknown result type (might be due to invalid IL or missing references)
			//IL_01fc: Unknown result type (might be due to invalid IL or missing references)
			//IL_0201: Unknown result type (might be due to invalid IL or missing references)
			Dictionary<string, List<double>> dictionary = new Dictionary<string, List<double>>();
			if (rowFields.Count > 0 && fieldIndexMap.TryGetValue(rowFields[0], out var value))
			{
				foreach (List<object> dataRow in dataRows)
				{
					if (value >= dataRow.Count)
					{
						continue;
					}
					string key = dataRow[value]?.ToString() ?? "";
					if (!dictionary.ContainsKey(key))
					{
						dictionary[key] = new List<double>(new double[valueFields.Count]);
					}
					for (int i = 0; i < valueFields.Count; i++)
					{
						(string, DataConsolidateFunctionValues) tuple = valueFields[i];
						if (!fieldIndexMap.TryGetValue(tuple.Item1, out var value2) || value2 >= dataRow.Count)
						{
							continue;
						}
						double result = 0.0;
						if (dataRow[value2] is double num)
						{
							result = num;
						}
						else if (dataRow[value2] is int num2)
						{
							result = num2;
						}
						else
						{
							double.TryParse(dataRow[value2]?.ToString(), out result);
						}
						if (tuple.Item2 == DataConsolidateFunctionValues.Sum || tuple.Item2 == DataConsolidateFunctionValues.Average)
						{
							dictionary[key][i] += result;
						}
						else if (tuple.Item2 == DataConsolidateFunctionValues.Count)
						{
							dictionary[key][i] += 1.0;
						}
						else if (tuple.Item2 == DataConsolidateFunctionValues.Maximum)
						{
							dictionary[key][i] = Math.Max(dictionary[key][i], result);
						}
						else if (tuple.Item2 == DataConsolidateFunctionValues.Minimum)
						{
							if (dictionary[key][i] == 0.0)
							{
								dictionary[key][i] = result;
							}
							else
							{
								dictionary[key][i] = Math.Min(dictionary[key][i], result);
							}
						}
					}
				}
			}
			List<string> categories = dictionary.Keys.OrderBy((string k) => k).ToList();
			ChartSpace val = new ChartSpace();
			((OpenXmlElement)val).AddNamespaceDeclaration("c", "http://schemas.openxmlformats.org/drawingml/2006/chart");
			((OpenXmlElement)val).AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main");
			Chart val2 = new Chart();
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AutoTitleDeleted
			{
				Val = BooleanValue.op_Implicit(true)
			} });
			PlotArea val3 = new PlotArea();
			((OpenXmlElement)val3).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Layout() });
			if (chartType == "pie")
			{
				GeneratePieChart(val3, categories, dictionary, valueFields);
			}
			else if (chartType == "line")
			{
				GenerateLineChart(val3, categories, dictionary, valueFields);
			}
			else
			{
				GenerateBarChart(val3, categories, dictionary, valueFields);
			}
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val3 });
			Legend val4 = new Legend();
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new LegendPosition
			{
				Val = EnumValue<LegendPositionValues>.op_Implicit(LegendPositionValues.Bottom)
			} });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Overlay
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val4 });
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new PlotVisibleOnly
			{
				Val = BooleanValue.op_Implicit(true)
			} });
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new DisplayBlanksAs
			{
				Val = EnumValue<DisplayBlanksAsValues>.op_Implicit(DisplayBlanksAsValues.Gap)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val2 });
			PrintSettings val5 = new PrintSettings();
			((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new HeaderFooter() });
			((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new PageMargins
			{
				Left = DoubleValue.op_Implicit(0.7),
				Right = DoubleValue.op_Implicit(0.7),
				Top = DoubleValue.op_Implicit(0.75),
				Bottom = DoubleValue.op_Implicit(0.75),
				Header = DoubleValue.op_Implicit(0.3),
				Footer = DoubleValue.op_Implicit(0.3)
			} });
			((OpenXmlElement)val5).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new PageSetup() });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val5 });
			chartPart.ChartSpace = val;
		}

		private static void GenerateBarChart(PlotArea plotArea, List<string> categories, Dictionary<string, List<double>> chartData, List<(string Field, DataConsolidateFunctionValues Function)> valueFields)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0006: Expected O, but got Unknown
			//IL_000f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			//IL_0015: Unknown result type (might be due to invalid IL or missing references)
			//IL_0025: Expected O, but got Unknown
			//IL_0033: Unknown result type (might be due to invalid IL or missing references)
			//IL_0038: Unknown result type (might be due to invalid IL or missing references)
			//IL_0039: Unknown result type (might be due to invalid IL or missing references)
			//IL_0049: Expected O, but got Unknown
			//IL_0057: Unknown result type (might be due to invalid IL or missing references)
			//IL_005c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0069: Expected O, but got Unknown
			//IL_0084: Unknown result type (might be due to invalid IL or missing references)
			//IL_008b: Expected O, but got Unknown
			//IL_0095: Unknown result type (might be due to invalid IL or missing references)
			//IL_009a: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a7: Expected O, but got Unknown
			//IL_00b6: Unknown result type (might be due to invalid IL or missing references)
			//IL_00bb: Unknown result type (might be due to invalid IL or missing references)
			//IL_00c8: Expected O, but got Unknown
			//IL_00cd: Unknown result type (might be due to invalid IL or missing references)
			//IL_00d4: Expected O, but got Unknown
			//IL_00df: Unknown result type (might be due to invalid IL or missing references)
			//IL_00f9: Unknown result type (might be due to invalid IL or missing references)
			//IL_00ff: Expected O, but got Unknown
			//IL_0160: Unknown result type (might be due to invalid IL or missing references)
			//IL_0165: Unknown result type (might be due to invalid IL or missing references)
			//IL_0176: Expected O, but got Unknown
			//IL_0184: Unknown result type (might be due to invalid IL or missing references)
			//IL_0189: Unknown result type (might be due to invalid IL or missing references)
			//IL_0196: Expected O, but got Unknown
			//IL_01a4: Unknown result type (might be due to invalid IL or missing references)
			//IL_01a9: Unknown result type (might be due to invalid IL or missing references)
			//IL_01b6: Expected O, but got Unknown
			BarChart val = new BarChart();
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new BarDirection
			{
				Val = EnumValue<BarDirectionValues>.op_Implicit(BarDirectionValues.Column)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new BarGrouping
			{
				Val = EnumValue<BarGroupingValues>.op_Implicit(BarGroupingValues.Clustered)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new VaryColors
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			uint num = 0u;
			foreach (var valueField in valueFields)
			{
				BarChartSeries val2 = new BarChartSeries();
				((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Index
				{
					Val = UInt32Value.op_Implicit(num)
				} });
				((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Order
				{
					Val = UInt32Value.op_Implicit(num)
				} });
				SeriesText val3 = new SeriesText();
				((OpenXmlElement)val3).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NumericValue(GetFunctionName(valueField.Function) + " of " + valueField.Field) });
				((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val3 });
				AppendCategoryAndValues((OpenXmlCompositeElement)(object)val2, categories, chartData, (int)num);
				((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val2 });
				num++;
			}
			AppendDataLabels((OpenXmlCompositeElement)(object)val);
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new GapWidth
			{
				Val = UInt16Value.op_Implicit((ushort)150)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AxisId
			{
				Val = UInt32Value.op_Implicit(1u)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AxisId
			{
				Val = UInt32Value.op_Implicit(2u)
			} });
			((OpenXmlElement)plotArea).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val });
			AppendCategoryAxis(plotArea);
			AppendValueAxis(plotArea);
		}

		private static void GenerateLineChart(PlotArea plotArea, List<string> categories, Dictionary<string, List<double>> chartData, List<(string Field, DataConsolidateFunctionValues Function)> valueFields)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0006: Expected O, but got Unknown
			//IL_000f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			//IL_0015: Unknown result type (might be due to invalid IL or missing references)
			//IL_0025: Expected O, but got Unknown
			//IL_0033: Unknown result type (might be due to invalid IL or missing references)
			//IL_0038: Unknown result type (might be due to invalid IL or missing references)
			//IL_0045: Expected O, but got Unknown
			//IL_0060: Unknown result type (might be due to invalid IL or missing references)
			//IL_0067: Expected O, but got Unknown
			//IL_0071: Unknown result type (might be due to invalid IL or missing references)
			//IL_0076: Unknown result type (might be due to invalid IL or missing references)
			//IL_0083: Expected O, but got Unknown
			//IL_0092: Unknown result type (might be due to invalid IL or missing references)
			//IL_0097: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a4: Expected O, but got Unknown
			//IL_00a9: Unknown result type (might be due to invalid IL or missing references)
			//IL_00b0: Expected O, but got Unknown
			//IL_00bb: Unknown result type (might be due to invalid IL or missing references)
			//IL_00d5: Unknown result type (might be due to invalid IL or missing references)
			//IL_00db: Expected O, but got Unknown
			//IL_0104: Unknown result type (might be due to invalid IL or missing references)
			//IL_0109: Unknown result type (might be due to invalid IL or missing references)
			//IL_010a: Unknown result type (might be due to invalid IL or missing references)
			//IL_011a: Expected O, but got Unknown
			//IL_011a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0120: Expected O, but got Unknown
			//IL_016f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0174: Unknown result type (might be due to invalid IL or missing references)
			//IL_0181: Expected O, but got Unknown
			//IL_018f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0194: Unknown result type (might be due to invalid IL or missing references)
			//IL_01a1: Expected O, but got Unknown
			//IL_01af: Unknown result type (might be due to invalid IL or missing references)
			//IL_01b4: Unknown result type (might be due to invalid IL or missing references)
			//IL_01c1: Expected O, but got Unknown
			//IL_01cf: Unknown result type (might be due to invalid IL or missing references)
			//IL_01d4: Unknown result type (might be due to invalid IL or missing references)
			//IL_01e1: Expected O, but got Unknown
			LineChart val = new LineChart();
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Grouping
			{
				Val = EnumValue<GroupingValues>.op_Implicit(GroupingValues.Standard)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new VaryColors
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			uint num = 0u;
			foreach (var valueField in valueFields)
			{
				LineChartSeries val2 = new LineChartSeries();
				((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Index
				{
					Val = UInt32Value.op_Implicit(num)
				} });
				((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Order
				{
					Val = UInt32Value.op_Implicit(num)
				} });
				SeriesText val3 = new SeriesText();
				((OpenXmlElement)val3).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NumericValue(GetFunctionName(valueField.Function) + " of " + valueField.Field) });
				((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val3 });
				((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Marker((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Symbol
				{
					Val = EnumValue<MarkerStyleValues>.op_Implicit(MarkerStyleValues.Circle)
				} }) });
				AppendCategoryAndValues((OpenXmlCompositeElement)(object)val2, categories, chartData, (int)num);
				((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val2 });
				num++;
			}
			AppendDataLabels((OpenXmlCompositeElement)(object)val);
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowMarker
			{
				Val = BooleanValue.op_Implicit(true)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Smooth
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AxisId
			{
				Val = UInt32Value.op_Implicit(1u)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AxisId
			{
				Val = UInt32Value.op_Implicit(2u)
			} });
			((OpenXmlElement)plotArea).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val });
			AppendCategoryAxis(plotArea);
			AppendValueAxis(plotArea);
		}

		private static void GeneratePieChart(PlotArea plotArea, List<string> categories, Dictionary<string, List<double>> chartData, List<(string Field, DataConsolidateFunctionValues Function)> valueFields)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0006: Expected O, but got Unknown
			//IL_000f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			//IL_0021: Expected O, but got Unknown
			//IL_002e: Unknown result type (might be due to invalid IL or missing references)
			//IL_0034: Expected O, but got Unknown
			//IL_003d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0042: Unknown result type (might be due to invalid IL or missing references)
			//IL_004f: Expected O, but got Unknown
			//IL_005d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0062: Unknown result type (might be due to invalid IL or missing references)
			//IL_006f: Expected O, but got Unknown
			//IL_0074: Unknown result type (might be due to invalid IL or missing references)
			//IL_007a: Expected O, but got Unknown
			//IL_0084: Unknown result type (might be due to invalid IL or missing references)
			//IL_009e: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a4: Expected O, but got Unknown
			//IL_00d2: Unknown result type (might be due to invalid IL or missing references)
			//IL_00d9: Expected O, but got Unknown
			//IL_00e3: Unknown result type (might be due to invalid IL or missing references)
			//IL_00e8: Unknown result type (might be due to invalid IL or missing references)
			//IL_00f5: Expected O, but got Unknown
			//IL_0104: Unknown result type (might be due to invalid IL or missing references)
			//IL_0109: Unknown result type (might be due to invalid IL or missing references)
			//IL_0116: Expected O, but got Unknown
			//IL_0125: Unknown result type (might be due to invalid IL or missing references)
			//IL_012a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0137: Expected O, but got Unknown
			//IL_0146: Unknown result type (might be due to invalid IL or missing references)
			//IL_014b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0158: Expected O, but got Unknown
			//IL_0167: Unknown result type (might be due to invalid IL or missing references)
			//IL_016c: Unknown result type (might be due to invalid IL or missing references)
			//IL_0179: Expected O, but got Unknown
			//IL_0188: Unknown result type (might be due to invalid IL or missing references)
			//IL_018d: Unknown result type (might be due to invalid IL or missing references)
			//IL_019a: Expected O, but got Unknown
			//IL_01b9: Unknown result type (might be due to invalid IL or missing references)
			//IL_01be: Unknown result type (might be due to invalid IL or missing references)
			//IL_01cb: Expected O, but got Unknown
			PieChart val = new PieChart();
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new VaryColors
			{
				Val = BooleanValue.op_Implicit(true)
			} });
			(string, DataConsolidateFunctionValues) tuple = valueFields[0];
			PieChartSeries val2 = new PieChartSeries();
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Index
			{
				Val = UInt32Value.op_Implicit(0u)
			} });
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Order
			{
				Val = UInt32Value.op_Implicit(0u)
			} });
			SeriesText val3 = new SeriesText();
			((OpenXmlElement)val3).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NumericValue(GetFunctionName(tuple.Item2) + " of " + tuple.Item1) });
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val3 });
			AppendCategoryAndValues((OpenXmlCompositeElement)(object)val2, categories, chartData, 0);
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val2 });
			DataLabels val4 = new DataLabels();
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowLegendKey
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowValue
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowCategoryName
			{
				Val = BooleanValue.op_Implicit(true)
			} });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowSeriesName
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowPercent
			{
				Val = BooleanValue.op_Implicit(true)
			} });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowBubbleSize
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val4 });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new FirstSliceAngle
			{
				Val = UInt16Value.op_Implicit((ushort)0)
			} });
			((OpenXmlElement)plotArea).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val });
		}

		private static void AppendCategoryAndValues(OpenXmlCompositeElement series, List<string> categories, Dictionary<string, List<double>> chartData, int seriesIndex)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0006: Expected O, but got Unknown
			//IL_0006: Unknown result type (might be due to invalid IL or missing references)
			//IL_000c: Expected O, but got Unknown
			//IL_0015: Unknown result type (might be due to invalid IL or missing references)
			//IL_001a: Unknown result type (might be due to invalid IL or missing references)
			//IL_002c: Expected O, but got Unknown
			//IL_004f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0055: Expected O, but got Unknown
			//IL_0055: Unknown result type (might be due to invalid IL or missing references)
			//IL_005a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0068: Expected O, but got Unknown
			//IL_009d: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a3: Expected O, but got Unknown
			//IL_00a3: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a9: Expected O, but got Unknown
			//IL_00b7: Unknown result type (might be due to invalid IL or missing references)
			//IL_00bd: Expected O, but got Unknown
			//IL_00cb: Unknown result type (might be due to invalid IL or missing references)
			//IL_00d0: Unknown result type (might be due to invalid IL or missing references)
			//IL_00e2: Expected O, but got Unknown
			//IL_011a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0120: Expected O, but got Unknown
			//IL_0120: Unknown result type (might be due to invalid IL or missing references)
			//IL_0125: Unknown result type (might be due to invalid IL or missing references)
			//IL_0133: Expected O, but got Unknown
			CategoryAxisData val = new CategoryAxisData();
			StringLiteral val2 = new StringLiteral();
			((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new PointCount
			{
				Val = UInt32Value.op_Implicit((uint)categories.Count)
			} });
			for (int i = 0; i < categories.Count; i++)
			{
				((OpenXmlElement)val2).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new StringPoint((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NumericValue(categories[i]) })
				{
					Index = UInt32Value.op_Implicit((uint)i)
				} });
			}
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val2 });
			((OpenXmlElement)series).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val });
			Values val3 = new Values();
			NumberLiteral val4 = new NumberLiteral();
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new FormatCode("General") });
			((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new PointCount
			{
				Val = UInt32Value.op_Implicit((uint)categories.Count)
			} });
			for (int j = 0; j < categories.Count; j++)
			{
				double num = chartData[categories[j]][seriesIndex];
				((OpenXmlElement)val4).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NumericPoint((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new NumericValue(num.ToString()) })
				{
					Index = UInt32Value.op_Implicit((uint)j)
				} });
			}
			((OpenXmlElement)val3).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val4 });
			((OpenXmlElement)series).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val3 });
		}

		private static void AppendDataLabels(OpenXmlCompositeElement chartElement)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0006: Expected O, but got Unknown
			//IL_000f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			//IL_0021: Expected O, but got Unknown
			//IL_002f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0034: Unknown result type (might be due to invalid IL or missing references)
			//IL_0041: Expected O, but got Unknown
			//IL_004f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0054: Unknown result type (might be due to invalid IL or missing references)
			//IL_0061: Expected O, but got Unknown
			//IL_006f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0074: Unknown result type (might be due to invalid IL or missing references)
			//IL_0081: Expected O, but got Unknown
			//IL_008f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0094: Unknown result type (might be due to invalid IL or missing references)
			//IL_00a1: Expected O, but got Unknown
			//IL_00af: Unknown result type (might be due to invalid IL or missing references)
			//IL_00b4: Unknown result type (might be due to invalid IL or missing references)
			//IL_00c1: Expected O, but got Unknown
			DataLabels val = new DataLabels();
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowLegendKey
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowValue
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowCategoryName
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowSeriesName
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowPercent
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new ShowBubbleSize
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)chartElement).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val });
		}

		private static void AppendCategoryAxis(PlotArea plotArea)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0006: Expected O, but got Unknown
			//IL_000f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			//IL_0021: Expected O, but got Unknown
			//IL_0037: Unknown result type (might be due to invalid IL or missing references)
			//IL_003c: Unknown result type (might be due to invalid IL or missing references)
			//IL_003d: Unknown result type (might be due to invalid IL or missing references)
			//IL_004d: Expected O, but got Unknown
			//IL_004d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0053: Expected O, but got Unknown
			//IL_0061: Unknown result type (might be due to invalid IL or missing references)
			//IL_0066: Unknown result type (might be due to invalid IL or missing references)
			//IL_0073: Expected O, but got Unknown
			//IL_0081: Unknown result type (might be due to invalid IL or missing references)
			//IL_0086: Unknown result type (might be due to invalid IL or missing references)
			//IL_0087: Unknown result type (might be due to invalid IL or missing references)
			//IL_0097: Expected O, but got Unknown
			//IL_00a5: Unknown result type (might be due to invalid IL or missing references)
			//IL_00aa: Unknown result type (might be due to invalid IL or missing references)
			//IL_00ab: Unknown result type (might be due to invalid IL or missing references)
			//IL_00bb: Expected O, but got Unknown
			//IL_00c9: Unknown result type (might be due to invalid IL or missing references)
			//IL_00ce: Unknown result type (might be due to invalid IL or missing references)
			//IL_00cf: Unknown result type (might be due to invalid IL or missing references)
			//IL_00df: Expected O, but got Unknown
			//IL_00ed: Unknown result type (might be due to invalid IL or missing references)
			//IL_00f2: Unknown result type (might be due to invalid IL or missing references)
			//IL_00f3: Unknown result type (might be due to invalid IL or missing references)
			//IL_0103: Expected O, but got Unknown
			//IL_0111: Unknown result type (might be due to invalid IL or missing references)
			//IL_0116: Unknown result type (might be due to invalid IL or missing references)
			//IL_0123: Expected O, but got Unknown
			//IL_0131: Unknown result type (might be due to invalid IL or missing references)
			//IL_0136: Unknown result type (might be due to invalid IL or missing references)
			//IL_0137: Unknown result type (might be due to invalid IL or missing references)
			//IL_0147: Expected O, but got Unknown
			//IL_0155: Unknown result type (might be due to invalid IL or missing references)
			//IL_015a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0167: Expected O, but got Unknown
			//IL_0175: Unknown result type (might be due to invalid IL or missing references)
			//IL_017a: Unknown result type (might be due to invalid IL or missing references)
			//IL_017b: Unknown result type (might be due to invalid IL or missing references)
			//IL_018b: Expected O, but got Unknown
			//IL_0199: Unknown result type (might be due to invalid IL or missing references)
			//IL_019e: Unknown result type (might be due to invalid IL or missing references)
			//IL_01ac: Expected O, but got Unknown
			CategoryAxis val = new CategoryAxis();
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AxisId
			{
				Val = UInt32Value.op_Implicit(1u)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Scaling((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Orientation
			{
				Val = EnumValue<OrientationValues>.op_Implicit(OrientationValues.MinMax)
			} }) });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Delete
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AxisPosition
			{
				Val = EnumValue<AxisPositionValues>.op_Implicit(AxisPositionValues.Bottom)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MajorTickMark
			{
				Val = EnumValue<TickMarkValues>.op_Implicit(TickMarkValues.Outside)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MinorTickMark
			{
				Val = EnumValue<TickMarkValues>.op_Implicit(TickMarkValues.None)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new TickLabelPosition
			{
				Val = EnumValue<TickLabelPositionValues>.op_Implicit(TickLabelPositionValues.NextTo)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new CrossingAxis
			{
				Val = UInt32Value.op_Implicit(2u)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Crosses
			{
				Val = EnumValue<CrossesValues>.op_Implicit(CrossesValues.AutoZero)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AutoLabeled
			{
				Val = BooleanValue.op_Implicit(true)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new LabelAlignment
			{
				Val = EnumValue<LabelAlignmentValues>.op_Implicit(LabelAlignmentValues.Center)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new LabelOffset
			{
				Val = UInt16Value.op_Implicit((ushort)100)
			} });
			((OpenXmlElement)plotArea).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val });
		}

		private static void AppendValueAxis(PlotArea plotArea)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0006: Expected O, but got Unknown
			//IL_000f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			//IL_0021: Expected O, but got Unknown
			//IL_0037: Unknown result type (might be due to invalid IL or missing references)
			//IL_003c: Unknown result type (might be due to invalid IL or missing references)
			//IL_003d: Unknown result type (might be due to invalid IL or missing references)
			//IL_004d: Expected O, but got Unknown
			//IL_004d: Unknown result type (might be due to invalid IL or missing references)
			//IL_0053: Expected O, but got Unknown
			//IL_0061: Unknown result type (might be due to invalid IL or missing references)
			//IL_0066: Unknown result type (might be due to invalid IL or missing references)
			//IL_0073: Expected O, but got Unknown
			//IL_0081: Unknown result type (might be due to invalid IL or missing references)
			//IL_0086: Unknown result type (might be due to invalid IL or missing references)
			//IL_0087: Unknown result type (might be due to invalid IL or missing references)
			//IL_0097: Expected O, but got Unknown
			//IL_00a5: Unknown result type (might be due to invalid IL or missing references)
			//IL_00ab: Expected O, but got Unknown
			//IL_00b9: Unknown result type (might be due to invalid IL or missing references)
			//IL_00be: Unknown result type (might be due to invalid IL or missing references)
			//IL_00bf: Unknown result type (might be due to invalid IL or missing references)
			//IL_00cf: Expected O, but got Unknown
			//IL_00dd: Unknown result type (might be due to invalid IL or missing references)
			//IL_00e2: Unknown result type (might be due to invalid IL or missing references)
			//IL_00e3: Unknown result type (might be due to invalid IL or missing references)
			//IL_00f3: Expected O, but got Unknown
			//IL_0101: Unknown result type (might be due to invalid IL or missing references)
			//IL_0106: Unknown result type (might be due to invalid IL or missing references)
			//IL_0107: Unknown result type (might be due to invalid IL or missing references)
			//IL_0117: Expected O, but got Unknown
			//IL_0125: Unknown result type (might be due to invalid IL or missing references)
			//IL_012a: Unknown result type (might be due to invalid IL or missing references)
			//IL_0137: Expected O, but got Unknown
			//IL_0145: Unknown result type (might be due to invalid IL or missing references)
			//IL_014a: Unknown result type (might be due to invalid IL or missing references)
			//IL_014b: Unknown result type (might be due to invalid IL or missing references)
			//IL_015b: Expected O, but got Unknown
			//IL_0169: Unknown result type (might be due to invalid IL or missing references)
			//IL_016e: Unknown result type (might be due to invalid IL or missing references)
			//IL_016f: Unknown result type (might be due to invalid IL or missing references)
			//IL_017f: Expected O, but got Unknown
			ValueAxis val = new ValueAxis();
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AxisId
			{
				Val = UInt32Value.op_Implicit(2u)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Scaling((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Orientation
			{
				Val = EnumValue<OrientationValues>.op_Implicit(OrientationValues.MinMax)
			} }) });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Delete
			{
				Val = BooleanValue.op_Implicit(false)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new AxisPosition
			{
				Val = EnumValue<AxisPositionValues>.op_Implicit(AxisPositionValues.Left)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MajorGridlines() });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MajorTickMark
			{
				Val = EnumValue<TickMarkValues>.op_Implicit(TickMarkValues.Outside)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new MinorTickMark
			{
				Val = EnumValue<TickMarkValues>.op_Implicit(TickMarkValues.None)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new TickLabelPosition
			{
				Val = EnumValue<TickLabelPositionValues>.op_Implicit(TickLabelPositionValues.NextTo)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new CrossingAxis
			{
				Val = UInt32Value.op_Implicit(1u)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new Crosses
			{
				Val = EnumValue<CrossesValues>.op_Implicit(CrossesValues.AutoZero)
			} });
			((OpenXmlElement)val).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)new CrossBetween
			{
				Val = EnumValue<CrossBetweenValues>.op_Implicit(CrossBetweenValues.Between)
			} });
			((OpenXmlElement)plotArea).Append((OpenXmlElement[])(object)new OpenXmlElement[1] { (OpenXmlElement)val });
		}

		private static (int Col, int Row) ParseCellReference(string cellRef)
		{
			Match match = Regex.Match(cellRef, "([A-Z]+)(\\d+)", RegexOptions.IgnoreCase);
			if (!match.Success)
			{
				return (Col: 0, Row: 1);
			}
			return (Col: ColumnToIndex(match.Groups[1].Value), Row: int.Parse(match.Groups[2].Value));
		}

		private static string GetFunctionName(DataConsolidateFunctionValues func)
		{
			//IL_0000: Unknown result type (might be due to invalid IL or missing references)
			//IL_0001: Unknown result type (might be due to invalid IL or missing references)
			//IL_0013: Unknown result type (might be due to invalid IL or missing references)
			//IL_0014: Unknown result type (might be due to invalid IL or missing references)
			//IL_0026: Unknown result type (might be due to invalid IL or missing references)
			//IL_0027: Unknown result type (might be due to invalid IL or missing references)
			//IL_0039: Unknown result type (might be due to invalid IL or missing references)
			//IL_003a: Unknown result type (might be due to invalid IL or missing references)
			//IL_004c: Unknown result type (might be due to invalid IL or missing references)
			//IL_004d: Unknown result type (might be due to invalid IL or missing references)
			//IL_005f: Unknown result type (might be due to invalid IL or missing references)
			//IL_0060: Unknown result type (might be due to invalid IL or missing references)
			//IL_0072: Unknown result type (might be due to invalid IL or missing references)
			//IL_0073: Unknown result type (might be due to invalid IL or missing references)
			//IL_0085: Unknown result type (might be due to invalid IL or missing references)
			//IL_0086: Unknown result type (might be due to invalid IL or missing references)
			//IL_0098: Unknown result type (might be due to invalid IL or missing references)
			//IL_0099: Unknown result type (might be due to invalid IL or missing references)
			if (func == DataConsolidateFunctionValues.Sum)
			{
				return "Sum";
			}
			if (func == DataConsolidateFunctionValues.Count)
			{
				return "Count";
			}
			if (func == DataConsolidateFunctionValues.Average)
			{
				return "Average";
			}
			if (func == DataConsolidateFunctionValues.Maximum)
			{
				return "Max";
			}
			if (func == DataConsolidateFunctionValues.Minimum)
			{
				return "Min";
			}
			if (func == DataConsolidateFunctionValues.Product)
			{
				return "Product";
			}
			if (func == DataConsolidateFunctionValues.CountNumbers)
			{
				return "CountNums";
			}
			if (func == DataConsolidateFunctionValues.StandardDeviation)
			{
				return "StdDev";
			}
			if (func == DataConsolidateFunctionValues.Variance)
			{
				return "Var";
			}
			return "Sum";
		}

		private static int ColumnToIndex(string col)
		{
			int num = 0;
			string text = col.ToUpper();
			foreach (char c in text)
			{
				num = num * 26 + (c - 65 + 1);
			}
			return num - 1;
		}

		private static string IndexToColumn(int idx)
		{
			string text = "";
			for (idx++; idx > 0; idx /= 26)
			{
				idx--;
				text = (char)(65 + idx % 26) + text;
			}
			return text;
		}

		private static void FixPivotCachePaths(string filePath)
		{
			string text = filePath + ".tmp";
			try
			{
				using (ZipArchive zipArchive = ZipFile.Open(filePath, ZipArchiveMode.Read))
				{
					using ZipArchive zipArchive2 = ZipFile.Open(text, ZipArchiveMode.Create);
					List<ZipArchiveEntry> list = zipArchive.Entries.ToList();
					Dictionary<string, string> dictionary = new Dictionary<string, string>();
					foreach (ZipArchiveEntry item in list)
					{
						if (item.FullName.StartsWith("pivotCache/", StringComparison.OrdinalIgnoreCase))
						{
							string value = "xl/" + item.FullName;
							dictionary[item.FullName] = value;
						}
					}
					foreach (ZipArchiveEntry item2 in list)
					{
						string entryName = item2.FullName;
						if (dictionary.TryGetValue(item2.FullName, out var value2))
						{
							entryName = value2;
						}
						ZipArchiveEntry zipArchiveEntry = zipArchive2.CreateEntry(entryName);
						using Stream stream = item2.Open();
						using Stream stream2 = zipArchiveEntry.Open();
						if (item2.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
						{
							FixRelationshipFile(stream, stream2, item2.FullName, dictionary);
						}
						else if (item2.FullName.Equals("[Content_Types].xml", StringComparison.OrdinalIgnoreCase))
						{
							FixContentTypesFile(stream, stream2, dictionary);
						}
						else
						{
							stream.CopyTo(stream2);
						}
					}
				}
				File.Delete(filePath);
				File.Move(text, filePath);
			}
			catch
			{
				if (File.Exists(text))
				{
					File.Delete(text);
				}
				throw;
			}
		}

		private static void FixRelationshipFile(Stream input, Stream output, string relsPath, Dictionary<string, string> pivotCacheMoves)
		{
			XNamespace xNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
			XDocument xDocument = XDocument.Load(input);
			string text = relsPath;
			if (relsPath.StartsWith("pivotCache/", StringComparison.OrdinalIgnoreCase))
			{
				text = "xl/" + relsPath;
			}
			string basePath = "";
			if (text.Contains("/_rels/"))
			{
				basePath = text.Substring(0, text.IndexOf("/_rels/") + 1);
			}
			foreach (XElement item in xDocument.Descendants(xNamespace + "Relationship"))
			{
				string text2 = item.Attribute("Target")?.Value;
				if (text2 != null && text2.StartsWith("/"))
				{
					string text3 = text2.TrimStart('/');
					if (pivotCacheMoves.TryGetValue(text3, out string value))
					{
						text3 = value;
					}
					string value2 = MakeRelativePath(basePath, text3);
					item.SetAttributeValue("Target", value2);
				}
			}
			xDocument.Save(output);
		}

		private static void FixContentTypesFile(Stream input, Stream output, Dictionary<string, string> pivotCacheMoves)
		{
			XNamespace xNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
			XDocument xDocument = XDocument.Load(input);
			foreach (XElement item in xDocument.Descendants(xNamespace + "Override"))
			{
				string text = item.Attribute("PartName")?.Value;
				if (text != null)
				{
					string key = text.TrimStart('/');
					if (pivotCacheMoves.TryGetValue(key, out string value))
					{
						item.SetAttributeValue("PartName", "/" + value);
					}
				}
			}
			xDocument.Save(output);
		}

		private static string MakeRelativePath(string basePath, string targetPath)
		{
			if (string.IsNullOrEmpty(basePath))
			{
				return targetPath;
			}
			List<string> list = (from s in basePath.TrimEnd('/').Split('/')
				where !string.IsNullOrEmpty(s)
				select s).ToList();
			List<string> list2 = (from s in targetPath.Split('/')
				where !string.IsNullOrEmpty(s)
				select s).ToList();
			int num;
			for (num = 0; num < list.Count && num < list2.Count && list[num].Equals(list2[num], StringComparison.OrdinalIgnoreCase); num++)
			{
			}
			List<string> list3 = new List<string>();
			for (int num2 = num; num2 < list.Count; num2++)
			{
				list3.Add("..");
			}
			for (int num3 = num; num3 < list2.Count; num3++)
			{
				list3.Add(list2[num3]);
			}
			return string.Join("/", list3);
		}
	}
	public class RecheckResult
	{
		public string Result { get; set; } = "pass";

		public int ErrorCount { get; set; }

		public int FormulaCount { get; set; }

		public Dictionary<string, ErrorInfo> ErrorsByType { get; set; } = new Dictionary<string, ErrorInfo>();

		public ZeroValueInfo ZeroValueCells { get; set; } = new ZeroValueInfo();

		public ImplicitArrayFormulaInfo ImplicitArrayFormulas { get; set; } = new ImplicitArrayFormulaInfo();

		public string? Error { get; set; }
	}
	public class ImplicitArrayFormulaInfo
	{
		public int Count { get; set; }

		public List<string> Cells { get; set; } = new List<string>();

		public List<string> Formulas { get; set; } = new List<string>();
	}
	public class ErrorInfo
	{
		public int Count { get; set; }

		public List<string> Cells { get; set; } = new List<string>();
	}
	public class ZeroValueInfo
	{
		public int Count { get; set; }

		public List<string> Cells { get; set; } = new List<string>();
	}
	public static class RecheckCommand
	{
		private static readonly string[] ExcelErrors = new string[7] { "#DIV/0!", "#NAME?", "#VALUE!", "#REF!", "#NULL!", "#NUM!", "#N/A" };

		private static readonly XNamespace MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

		private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

		private const string MacroContent = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<!DOCTYPE script:module PUBLIC \"-//OpenOffice.org//DTD OfficeDocument 1.0//EN\" \"module.dtd\">\n<script:module xmlns:script=\"http://openoffice.org/2000/script\" script:name=\"Module1\" script:language=\"StarBasic\">\n    Sub RecalculateAndSave()\n      ThisComponent.calculateAll()\n      ThisComponent.store()\n      ThisComponent.close(True)\n    End Sub\n</script:module>";

		private static readonly string[] ImplicitArrayPatterns = new string[3] { "MATCH\\s*\\(\\s*TRUE\\s*\\(\\s*\\)\\s*,", "MATCH\\s*\\([^,]+[<>=]+[^,]+,", "INDEX\\s*\\([^,]+,\\s*MATCH\\s*\\(\\s*TRUE" };

		public static int Run(string[] args)
		{
			if (args.Length < 1)
			{
				Console.WriteLine("[Help] KimiXlsx recheck <excel_file_path> [--no-recalc] [timeout_seconds]");
				Console.WriteLine("  --no-recalc: Skip LibreOffice recalculation, read cached values directly");
				Console.WriteLine("               Use this to detect errors that only appear in MS Excel");
				return 1;
			}
			string filename = args[0];
			bool skipRecalc = args.Contains("--no-recalc");
			int result;
			int timeout = (from a in args
				where !a.StartsWith("-") && a != filename
				select (!int.TryParse(a, out result)) ? 30 : result).FirstOrDefault(30);
			RecheckResult recheckResult = Recheck(filename, timeout, skipRecalc);
			Console.Write(FormatYamlOutput(recheckResult));
			if (recheckResult.Error == null && recheckResult.ErrorCount <= 0)
			{
				return 0;
			}
			return 1;
		}

		private static string GetMacroDirectory()
		{
			if (RuntimeInformation.IsOSPlatform(OSPlatform.OSX))
			{
				return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Library/Application Support/LibreOffice/4/user/basic/Standard");
			}
			return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".config/libreoffice/4/user/basic/Standard");
		}

		private static string GetMacroFilePath()
		{
			return Path.Combine(GetMacroDirectory(), "Module1.xba");
		}

		private static bool IsMacroConfigured()
		{
			string macroFilePath = GetMacroFilePath();
			if (!File.Exists(macroFilePath))
			{
				return false;
			}
			try
			{
				return File.ReadAllText(macroFilePath).Contains("RecalculateAndSave");
			}
			catch
			{
				return false;
			}
		}

		public static bool SetupLibreOfficeMacro()
		{
			if (IsMacroConfigured())
			{
				return true;
			}
			string macroDirectory = GetMacroDirectory();
			string macroFilePath = GetMacroFilePath();
			if (!Directory.Exists(macroDirectory))
			{
				try
				{
					using Process process = Process.Start(new ProcessStartInfo
					{
						FileName = "soffice",
						Arguments = "--headless --terminate_after_init",
						RedirectStandardOutput = true,
						RedirectStandardError = true,
						UseShellExecute = false
					});
					process?.WaitForExit(10000);
					Directory.CreateDirectory(macroDirectory);
				}
				catch
				{
					return false;
				}
			}
			try
			{
				File.WriteAllText(macroFilePath, "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<!DOCTYPE script:module PUBLIC \"-//OpenOffice.org//DTD OfficeDocument 1.0//EN\" \"module.dtd\">\n<script:module xmlns:script=\"http://openoffice.org/2000/script\" script:name=\"Module1\" script:language=\"StarBasic\">\n    Sub RecalculateAndSave()\n      ThisComponent.calculateAll()\n      ThisComponent.store()\n      ThisComponent.close(True)\n    End Sub\n</script:module>");
				return true;
			}
			catch
			{
				return false;
			}
		}

		public static string? RecalculateWithLibreOffice(string absPath, int timeout)
		{
			if (!SetupLibreOfficeMacro())
			{
				return "Failed to setup LibreOffice macro";
			}
			string arguments = "--headless --norestore \"vnd.sun.star.script:Standard.Module1.RecalculateAndSave?language=Basic&location=application\" \"" + absPath + "\"";
			try
			{
				using Process process = Process.Start(new ProcessStartInfo
				{
					FileName = "soffice",
					Arguments = arguments,
					RedirectStandardOutput = true,
					RedirectStandardError = true,
					UseShellExecute = false
				});
				if (process == null)
				{
					return "Failed to start LibreOffice";
				}
				if (!process.WaitForExit(timeout * 1000))
				{
					process.Kill();
					return "LibreOffice timed out";
				}
				if (process.ExitCode != 0 && process.ExitCode != 124)
				{
					string text = process.StandardError.ReadToEnd();
					if (text.Contains("Module1") || !text.Contains("RecalculateAndSave"))
					{
						return "LibreOffice macro not configured properly";
					}
					return text;
				}
				return null;
			}
			catch (Exception ex)
			{
				return ex.Message;
			}
		}

		private static bool IsImplicitArrayFormula(string formula)
		{
			if (string.IsNullOrEmpty(formula))
			{
				return false;
			}
			string text = formula.ToUpperInvariant();
			if (text.Contains("MATCH") && text.Contains("TRUE") && Regex.IsMatch(text, "MATCH\\s*\\(\\s*TRUE\\s*\\(\\s*\\)\\s*,.*[<>=]"))
			{
				return true;
			}
			if (text.Contains("MATCH") && Regex.IsMatch(text, "MATCH\\s*\\([^)]*\\([^)]*[<>=]"))
			{
				return true;
			}
			return false;
		}

		public static (int totalErrors, Dictionary<string, List<string>> errorDetails, int formulaCount, List<string> zeroFormulaCells, List<(string cell, string formula)> implicitArrayFormulas) ScanWithOoxml(string filepath)
		{
			Dictionary<string, List<string>> dictionary = ExcelErrors.ToDictionary((string e) => e, (string e) => new List<string>());
			int num = 0;
			int num2 = 0;
			List<string> list = new List<string>();
			List<(string, string)> list2 = new List<(string, string)>();
			using ZipArchive zipArchive = ZipFile.OpenRead(filepath);
			ZipArchiveEntry entry = zipArchive.GetEntry("xl/workbook.xml");
			ZipArchiveEntry entry2 = zipArchive.GetEntry("xl/_rels/workbook.xml.rels");
			if (entry == null || entry2 == null)
			{
				return (totalErrors: num, errorDetails: dictionary, formulaCount: num2, zeroFormulaCells: list, implicitArrayFormulas: list2);
			}
			XDocument xDocument = XDocument.Load(entry.Open());
			XDocument xDocument2 = XDocument.Load(entry2.Open());
			var list3 = (from s in xDocument.Descendants(MainNs + "sheet")
				select new
				{
					Name = (s.Attribute("name")?.Value ?? ""),
					RId = (s.Attribute(RelNs + "id")?.Value ?? "")
				}).ToList();
			Dictionary<string, string> dictionary2 = (from e in xDocument2.Descendants()
				where e.Name.LocalName == "Relationship"
				select e).ToDictionary((XElement r) => r.Attribute("Id")?.Value ?? "", (XElement r) => r.Attribute("Target")?.Value ?? "");
			foreach (var item in list3)
			{
				if (!dictionary2.TryGetValue(item.RId, out var value))
				{
					continue;
				}
				string entryName = (value.StartsWith("/") ? value.Substring(1) : ("xl/" + value));
				ZipArchiveEntry entry3 = zipArchive.GetEntry(entryName);
				if (entry3 == null)
				{
					continue;
				}
				XElement xElement = XDocument.Load(entry3.Open()).Descendants(MainNs + "sheetData").FirstOrDefault();
				if (xElement == null)
				{
					continue;
				}
				foreach (XElement item2 in xElement.Descendants(MainNs + "row"))
				{
					foreach (XElement item3 in item2.Descendants(MainNs + "c"))
					{
						string text = item3.Attribute("r")?.Value ?? "";
						string text2 = item3.Element(MainNs + "f")?.Value;
						string text3 = item3.Element(MainNs + "v")?.Value;
						if (text2 != null)
						{
							num2++;
							if (text3 != null && double.TryParse(text3, out var result) && result == 0.0)
							{
								list.Add(item.Name + "!" + text);
							}
							if (!(item3.Element(MainNs + "f")?.Attribute("t")?.Value == "array") && IsImplicitArrayFormula(text2))
							{
								list2.Add((item.Name + "!" + text, text2));
							}
						}
						if (text3 == null)
						{
							continue;
						}
						string[] excelErrors = ExcelErrors;
						foreach (string text4 in excelErrors)
						{
							if (text3.Contains(text4))
							{
								dictionary[text4].Add(item.Name + "!" + text);
								num++;
								break;
							}
						}
					}
				}
			}
			return (totalErrors: num, errorDetails: dictionary, formulaCount: num2, zeroFormulaCells: list, implicitArrayFormulas: list2);
		}

		public static RecheckResult Recheck(string filename, int timeout = 30, bool skipRecalc = false)
		{
			if (!File.Exists(filename))
			{
				return new RecheckResult
				{
					Error = "File " + filename + " does not exist"
				};
			}
			string fullPath = Path.GetFullPath(filename);
			if (!skipRecalc)
			{
				string text = RecalculateWithLibreOffice(fullPath, timeout);
				if (text != null)
				{
					return new RecheckResult
					{
						Error = text
					};
				}
			}
			try
			{
				(int totalErrors, Dictionary<string, List<string>> errorDetails, int formulaCount, List<string> zeroFormulaCells, List<(string cell, string formula)> implicitArrayFormulas) tuple = ScanWithOoxml(fullPath);
				int item = tuple.totalErrors;
				Dictionary<string, List<string>> item2 = tuple.errorDetails;
				int item3 = tuple.formulaCount;
				List<string> item4 = tuple.zeroFormulaCells;
				List<(string, string)> item5 = tuple.implicitArrayFormulas;
				int num = item + item5.Count;
				RecheckResult recheckResult = new RecheckResult
				{
					Result = ((num == 0) ? "pass" : "has_errors"),
					ErrorCount = num,
					FormulaCount = item3,
					ZeroValueCells = new ZeroValueInfo
					{
						Count = item4.Count,
						Cells = item4.Take(20).ToList()
					},
					ImplicitArrayFormulas = new ImplicitArrayFormulaInfo
					{
						Count = item5.Count,
						Cells = (from x in item5.Take(10)
							select x.cell).ToList(),
						Formulas = (from x in item5.Take(10)
							select x.formula).ToList()
					}
				};
				foreach (var (key, list2) in item2)
				{
					if (list2.Count > 0)
					{
						recheckResult.ErrorsByType[key] = new ErrorInfo
						{
							Count = list2.Count,
							Cells = list2.Take(20).ToList()
						};
					}
				}
				return recheckResult;
			}
			catch (Exception ex)
			{
				return new RecheckResult
				{
					Error = ex.Message
				};
			}
		}

		public static string FormatYamlOutput(RecheckResult result)
		{
			StringBuilder stringBuilder = new StringBuilder();
			StringBuilder stringBuilder2;
			StringBuilder.AppendInterpolatedStringHandler handler;
			if (result.Error != null)
			{
				stringBuilder2 = stringBuilder;
				StringBuilder stringBuilder3 = stringBuilder2;
				handler = new StringBuilder.AppendInterpolatedStringHandler(7, 1, stringBuilder2);
				handler.AppendLiteral("error: ");
				handler.AppendFormatted(result.Error);
				stringBuilder3.AppendLine(ref handler);
				return stringBuilder.ToString();
			}
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder4 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(8, 1, stringBuilder2);
			handler.AppendLiteral("result: ");
			handler.AppendFormatted(result.Result);
			stringBuilder4.AppendLine(ref handler);
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder5 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(15, 1, stringBuilder2);
			handler.AppendLiteral("formula_count: ");
			handler.AppendFormatted(result.FormulaCount);
			stringBuilder5.AppendLine(ref handler);
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder6 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(13, 1, stringBuilder2);
			handler.AppendLiteral("error_count: ");
			handler.AppendFormatted(result.ErrorCount);
			stringBuilder6.AppendLine(ref handler);
			if (result.ErrorsByType.Count > 0)
			{
				stringBuilder.AppendLine("errors:");
				foreach (KeyValuePair<string, ErrorInfo> item in result.ErrorsByType)
				{
					item.Deconstruct(out var key, out var value);
					string value2 = key;
					ErrorInfo errorInfo = value;
					stringBuilder2 = stringBuilder;
					StringBuilder stringBuilder7 = stringBuilder2;
					handler = new StringBuilder.AppendInterpolatedStringHandler(3, 1, stringBuilder2);
					handler.AppendLiteral("  ");
					handler.AppendFormatted(value2);
					handler.AppendLiteral(":");
					stringBuilder7.AppendLine(ref handler);
					stringBuilder2 = stringBuilder;
					StringBuilder stringBuilder8 = stringBuilder2;
					handler = new StringBuilder.AppendInterpolatedStringHandler(11, 1, stringBuilder2);
					handler.AppendLiteral("    count: ");
					handler.AppendFormatted(errorInfo.Count);
					stringBuilder8.AppendLine(ref handler);
					if (errorInfo.Cells.Count <= 0)
					{
						continue;
					}
					stringBuilder.AppendLine("    cells:");
					foreach (string cell in errorInfo.Cells)
					{
						stringBuilder2 = stringBuilder;
						StringBuilder stringBuilder9 = stringBuilder2;
						handler = new StringBuilder.AppendInterpolatedStringHandler(8, 1, stringBuilder2);
						handler.AppendLiteral("      - ");
						handler.AppendFormatted(cell);
						stringBuilder9.AppendLine(ref handler);
					}
				}
			}
			if (result.ZeroValueCells.Count > 0)
			{
				stringBuilder.AppendLine("zero_value_cells:");
				stringBuilder2 = stringBuilder;
				StringBuilder stringBuilder10 = stringBuilder2;
				handler = new StringBuilder.AppendInterpolatedStringHandler(9, 1, stringBuilder2);
				handler.AppendLiteral("  count: ");
				handler.AppendFormatted(result.ZeroValueCells.Count);
				stringBuilder10.AppendLine(ref handler);
				if (result.ZeroValueCells.Cells.Count > 0)
				{
					stringBuilder.AppendLine("  cells:");
					foreach (string cell2 in result.ZeroValueCells.Cells)
					{
						stringBuilder2 = stringBuilder;
						StringBuilder stringBuilder11 = stringBuilder2;
						handler = new StringBuilder.AppendInterpolatedStringHandler(6, 1, stringBuilder2);
						handler.AppendLiteral("    - ");
						handler.AppendFormatted(cell2);
						stringBuilder11.AppendLine(ref handler);
					}
				}
			}
			if (result.ImplicitArrayFormulas.Count > 0)
			{
				stringBuilder.AppendLine("implicit_array_formulas:");
				stringBuilder2 = stringBuilder;
				StringBuilder stringBuilder12 = stringBuilder2;
				handler = new StringBuilder.AppendInterpolatedStringHandler(9, 1, stringBuilder2);
				handler.AppendLiteral("  count: ");
				handler.AppendFormatted(result.ImplicitArrayFormulas.Count);
				stringBuilder12.AppendLine(ref handler);
				stringBuilder.AppendLine("  note: \"These formulas require CSE (Ctrl+Shift+Enter) in MS Excel but work in LibreOffice. They will show #N/A in Excel!\"");
				if (result.ImplicitArrayFormulas.Cells.Count > 0)
				{
					stringBuilder.AppendLine("  cells:");
					for (int i = 0; i < result.ImplicitArrayFormulas.Cells.Count; i++)
					{
						stringBuilder2 = stringBuilder;
						StringBuilder stringBuilder13 = stringBuilder2;
						handler = new StringBuilder.AppendInterpolatedStringHandler(12, 1, stringBuilder2);
						handler.AppendLiteral("    - cell: ");
						handler.AppendFormatted(result.ImplicitArrayFormulas.Cells[i]);
						stringBuilder13.AppendLine(ref handler);
						stringBuilder2 = stringBuilder;
						StringBuilder stringBuilder14 = stringBuilder2;
						handler = new StringBuilder.AppendInterpolatedStringHandler(17, 1, stringBuilder2);
						handler.AppendLiteral("      formula: \"");
						handler.AppendFormatted(result.ImplicitArrayFormulas.Formulas[i]);
						handler.AppendLiteral("\"");
						stringBuilder14.AppendLine(ref handler);
					}
				}
			}
			return stringBuilder.ToString();
		}
	}
	public class Issue
	{
		public string Type { get; set; } = "";

		public string Location { get; set; } = "";

		public string Formula { get; set; } = "";

		public string IssueDescription { get; set; } = "";

		public string? ExpectedPattern { get; set; }

		public string? ActualPattern { get; set; }
	}
	public class ValidationResult
	{
		public int TotalIssues { get; set; }

		public Dictionary<string, int> IssuesByType { get; set; } = new Dictionary<string, int>();

		public List<Issue> Issues { get; set; } = new List<Issue>();

		public string? Error { get; set; }
	}
	public static class ReferenceCheckCommand
	{
		private static readonly Regex CellReferencePattern = new Regex("\\$?[A-Z]+\\$?\\d+(?::\\$?[A-Z]+\\$?\\d+)?", RegexOptions.Compiled);

		private static readonly Regex RowNumberPattern = new Regex("\\d+", RegexOptions.Compiled);

		private static readonly Regex HeaderReferencePattern = new Regex("[A-Z]+1(?:[^0-9]|$)", RegexOptions.Compiled);

		private static readonly Regex AggregatePattern = new Regex("(SUM|AVERAGE|COUNT)\\s*\\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);

		private static readonly Regex RangePattern = new Regex("([A-Z]+)(\\d+):([A-Z]+)(\\d+)", RegexOptions.Compiled);

		private static readonly Regex CellRefNormalize = new Regex("([A-Z]+)(\\d+)", RegexOptions.Compiled);

		public static int Run(string[] args)
		{
			if (args.Length < 1)
			{
				Console.WriteLine("[Help] KimiXlsx reference-check <excel_file_path>");
				return 1;
			}
			ValidationResult validationResult = ValidateFormulas(args[0]);
			Console.Write(FormatYamlOutput(validationResult));
			return (validationResult.Error != null) ? 1 : 0;
		}

		public static List<string> ExtractCellReferences(string formula)
		{
			return (from m in CellReferencePattern.Matches(formula)
				select m.Value).ToList();
		}

		public static string NormalizeFormula(string formula, int row, int col)
		{
			return CellRefNormalize.Replace(formula, delegate(Match match)
			{
				string value = match.Groups[1].Value;
				int num = int.Parse(match.Groups[2].Value) - row;
				return $"{value}{{{((num >= 0) ? "+" : "")}{num}}}";
			});
		}

		public static List<Issue> AnalyzeFormulaReferences(IXLWorksheet ws, string sheetName, int maxDataRow, int maxDataCol)
		{
			List<Issue> list = new List<Issue>();
			foreach (IXLCell item in (IEnumerable<IXLCell>)((IXLRangeBase)ws).CellsUsed())
			{
				if (!item.HasFormula)
				{
					continue;
				}
				string formulaA = item.FormulaA1;
				string location = $"{sheetName}!{item.Address}";
				foreach (string item2 in ExtractCellReferences(formulaA))
				{
					if (!item2.Contains(':'))
					{
						continue;
					}
					string[] array = item2.Split(':');
					Match match = RowNumberPattern.Match(array[1]);
					if (match.Success)
					{
						int num = int.Parse(match.Value);
						if ((double)num > (double)maxDataRow * 1.5)
						{
							list.Add(new Issue
							{
								Type = "oversized_range",
								Location = location,
								Formula = formulaA,
								IssueDescription = $"Reference range extends to row {num}, but data only goes to row {maxDataRow}"
							});
						}
					}
				}
				if (HeaderReferencePattern.IsMatch(formulaA))
				{
					list.Add(new Issue
					{
						Type = "header_reference",
						Location = location,
						Formula = formulaA,
						IssueDescription = "Possible reference to header row (row 1)"
					});
				}
				if (!AggregatePattern.IsMatch(formulaA))
				{
					continue;
				}
				Match match2 = RangePattern.Match(formulaA);
				if (match2.Success)
				{
					int num2 = int.Parse(match2.Groups[2].Value);
					int num3 = int.Parse(match2.Groups[4].Value) - num2 + 1;
					if (num3 <= 2)
					{
						list.Add(new Issue
						{
							Type = "small_aggregate_range",
							Location = location,
							Formula = formulaA,
							IssueDescription = $"Aggregate function only covers {num3} cells, data may be missing"
						});
					}
				}
			}
			return list;
		}

		public static List<Issue> CheckFormulaConsistency(IXLWorksheet ws, string sheetName)
		{
			List<Issue> list = new List<Issue>();
			Dictionary<string, List<(string, string, string, int)>> dictionary = new Dictionary<string, List<(string, string, string, int)>>();
			foreach (IXLCell item2 in (IEnumerable<IXLCell>)((IXLRangeBase)ws).CellsUsed())
			{
				if (item2.HasFormula)
				{
					string columnLetter = item2.Address.ColumnLetter;
					string item = NormalizeFormula(item2.FormulaA1, item2.Address.RowNumber, item2.Address.ColumnNumber);
					if (!dictionary.ContainsKey(columnLetter))
					{
						dictionary[columnLetter] = new List<(string, string, string, int)>();
					}
					dictionary[columnLetter].Add(($"{sheetName}!{item2.Address}", item2.FormulaA1, item, item2.Address.RowNumber));
				}
			}
			foreach (var (_, list3) in dictionary)
			{
				if (list3.Count < 3)
				{
					continue;
				}
				KeyValuePair<string, int> keyValuePair2 = (from kv in (from f in list3
						group f by f.Normalized).ToDictionary((IGrouping<string, (string Cell, string Formula, string Normalized, int Row)> g) => g.Key, (IGrouping<string, (string Cell, string Formula, string Normalized, int Row)> g) => g.Count())
					orderby kv.Value descending
					select kv).First();
				foreach (var item3 in list3)
				{
					if (item3.Item3 != keyValuePair2.Key)
					{
						list.Add(new Issue
						{
							Type = "inconsistent_formula",
							Location = item3.Item1,
							Formula = item3.Item2,
							IssueDescription = $"This column has {keyValuePair2.Value} cells using a different formula pattern",
							ExpectedPattern = keyValuePair2.Key,
							ActualPattern = item3.Item3
						});
					}
				}
			}
			return list;
		}

		public static ValidationResult ValidateFormulas(string filename)
		{
			//IL_0001: Unknown result type (might be due to invalid IL or missing references)
			//IL_0007: Expected O, but got Unknown
			try
			{
				XLWorkbook val = new XLWorkbook(filename);
				try
				{
					List<Issue> list = new List<Issue>();
					Dictionary<string, int> dictionary = new Dictionary<string, int>
					{
						["oversized_range"] = 0,
						["header_reference"] = 0,
						["small_aggregate_range"] = 0,
						["inconsistent_formula"] = 0
					};
					foreach (IXLWorksheet item in (IEnumerable<IXLWorksheet>)val.Worksheets)
					{
						string name = item.Name;
						IXLRow obj = item.LastRowUsed();
						int maxDataRow = ((obj == null) ? 1 : obj.RowNumber());
						IXLColumn obj2 = item.LastColumnUsed();
						int maxDataCol = ((obj2 == null) ? 1 : obj2.ColumnNumber());
						List<Issue> collection = AnalyzeFormulaReferences(item, name, maxDataRow, maxDataCol);
						list.AddRange(collection);
						List<Issue> collection2 = CheckFormulaConsistency(item, name);
						list.AddRange(collection2);
					}
					foreach (Issue item2 in list)
					{
						if (dictionary.ContainsKey(item2.Type))
						{
							dictionary[item2.Type]++;
						}
					}
					return new ValidationResult
					{
						TotalIssues = list.Count,
						IssuesByType = dictionary,
						Issues = list
					};
				}
				finally
				{
					((IDisposable)val)?.Dispose();
				}
			}
			catch (Exception ex)
			{
				return new ValidationResult
				{
					Error = ex.Message
				};
			}
		}

		public static string FormatYamlOutput(ValidationResult result)
		{
			StringBuilder stringBuilder = new StringBuilder();
			StringBuilder stringBuilder2;
			StringBuilder.AppendInterpolatedStringHandler handler;
			if (result.Error != null)
			{
				stringBuilder2 = stringBuilder;
				StringBuilder stringBuilder3 = stringBuilder2;
				handler = new StringBuilder.AppendInterpolatedStringHandler(7, 1, stringBuilder2);
				handler.AppendLiteral("error: ");
				handler.AppendFormatted(result.Error);
				stringBuilder3.AppendLine(ref handler);
				return stringBuilder.ToString();
			}
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder4 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(8, 1, stringBuilder2);
			handler.AppendLiteral("result: ");
			handler.AppendFormatted((result.TotalIssues == 0) ? "pass" : "has_issues");
			stringBuilder4.AppendLine(ref handler);
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder5 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(14, 1, stringBuilder2);
			handler.AppendLiteral("total_issues: ");
			handler.AppendFormatted(result.TotalIssues);
			stringBuilder5.AppendLine(ref handler);
			stringBuilder.AppendLine("issues_by_type:");
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder6 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(19, 1, stringBuilder2);
			handler.AppendLiteral("  oversized_range: ");
			handler.AppendFormatted(result.IssuesByType.GetValueOrDefault("oversized_range", 0));
			stringBuilder6.AppendLine(ref handler);
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder7 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(20, 1, stringBuilder2);
			handler.AppendLiteral("  header_reference: ");
			handler.AppendFormatted(result.IssuesByType.GetValueOrDefault("header_reference", 0));
			stringBuilder7.AppendLine(ref handler);
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder8 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(25, 1, stringBuilder2);
			handler.AppendLiteral("  small_aggregate_range: ");
			handler.AppendFormatted(result.IssuesByType.GetValueOrDefault("small_aggregate_range", 0));
			stringBuilder8.AppendLine(ref handler);
			stringBuilder2 = stringBuilder;
			StringBuilder stringBuilder9 = stringBuilder2;
			handler = new StringBuilder.AppendInterpolatedStringHandler(24, 1, stringBuilder2);
			handler.AppendLiteral("  inconsistent_formula: ");
			handler.AppendFormatted(result.IssuesByType.GetValueOrDefault("inconsistent_formula", 0));
			stringBuilder9.AppendLine(ref handler);
			if (result.Issues.Count > 0)
			{
				stringBuilder.AppendLine("issues:");
				foreach (Issue item in result.Issues.Take(20))
				{
					stringBuilder2 = stringBuilder;
					StringBuilder stringBuilder10 = stringBuilder2;
					handler = new StringBuilder.AppendInterpolatedStringHandler(10, 1, stringBuilder2);
					handler.AppendLiteral("  - type: ");
					handler.AppendFormatted(item.Type);
					stringBuilder10.AppendLine(ref handler);
					stringBuilder2 = stringBuilder;
					StringBuilder stringBuilder11 = stringBuilder2;
					handler = new StringBuilder.AppendInterpolatedStringHandler(14, 1, stringBuilder2);
					handler.AppendLiteral("    location: ");
					handler.AppendFormatted(item.Location);
					stringBuilder11.AppendLine(ref handler);
					stringBuilder2 = stringBuilder;
					StringBuilder stringBuilder12 = stringBuilder2;
					handler = new StringBuilder.AppendInterpolatedStringHandler(13, 1, stringBuilder2);
					handler.AppendLiteral("    formula: ");
					handler.AppendFormatted(item.Formula);
					stringBuilder12.AppendLine(ref handler);
					stringBuilder2 = stringBuilder;
					StringBuilder stringBuilder13 = stringBuilder2;
					handler = new StringBuilder.AppendInterpolatedStringHandler(11, 1, stringBuilder2);
					handler.AppendLiteral("    issue: ");
					handler.AppendFormatted(item.IssueDescription);
					stringBuilder13.AppendLine(ref handler);
					if (item.ExpectedPattern != null)
					{
						stringBuilder2 = stringBuilder;
						StringBuilder stringBuilder14 = stringBuilder2;
						handler = new StringBuilder.AppendInterpolatedStringHandler(22, 1, stringBuilder2);
						handler.AppendLiteral("    expected_pattern: ");
						handler.AppendFormatted(item.ExpectedPattern);
						stringBuilder14.AppendLine(ref handler);
					}
					if (item.ActualPattern != null)
					{
						stringBuilder2 = stringBuilder;
						StringBuilder stringBuilder15 = stringBuilder2;
						handler = new StringBuilder.AppendInterpolatedStringHandler(20, 1, stringBuilder2);
						handler.AppendLiteral("    actual_pattern: ");
						handler.AppendFormatted(item.ActualPattern);
						stringBuilder15.AppendLine(ref handler);
					}
				}
				if (result.Issues.Count > 20)
				{
					stringBuilder2 = stringBuilder;
					StringBuilder stringBuilder16 = stringBuilder2;
					handler = new StringBuilder.AppendInterpolatedStringHandler(24, 1, stringBuilder2);
					handler.AppendLiteral("  # ... and ");
					handler.AppendFormatted(result.Issues.Count - 20);
					handler.AppendLiteral(" more issues");
					stringBuilder16.AppendLine(ref handler);
				}
			}
			return stringBuilder.ToString();
		}
	}
	public class ValidationIssue
	{
		public string ErrorType { get; set; } = "";

		public string Description { get; set; } = "";

		public string? Path { get; set; }

		public string? Part { get; set; }

		public bool Ignored { get; set; }

		public string? IgnoreReason { get; set; }
	}
	public class OpenXmlValidationResult
	{
		public string File { get; set; } = "";

		public string Status { get; set; } = "pass";

		public int TotalErrors { get; set; }

		public int IgnoredErrors { get; set; }

		public int CriticalErrors { get; set; }

		public Dictionary<string, int> ErrorsByType { get; set; } = new Dictionary<string, int>();

		public List<ValidationIssue> Errors { get; set; } = new List<ValidationIssue>();

		public List<ValidationIssue> IgnoredIssues { get; set; } = new List<ValidationIssue>();

		public string? FatalError { get; set; }
	}
	public static class ValidateCommand
	{
		private static readonly List<string> SafeToIgnorePatterns = new List<string>
		{
			"unexpected child element.*:sz", "unexpected child element.*:color", "unexpected child element.*:name", "unexpected child element.*:family", "unexpected child element.*:scheme", "unexpected child element.*:charset", "unexpected child element.*:b\\b", "unexpected child element.*:i\\b", "unexpected child element.*:u\\b", "unexpected child element.*:strike",
			"unexpected child element.*:outline", "unexpected child element.*:shadow", "unexpected child element.*:condense", "unexpected child element.*:extend", "element 'font' has invalid child element", "The element has invalid child element.*font", "unexpected child element.*:fgColor", "unexpected child element.*:bgColor", "unexpected child element.*:patternFill", "element 'fill' has invalid child element",
			"element 'patternFill' has invalid child element", "unexpected child element.*:left", "unexpected child element.*:right", "unexpected child element.*:top", "unexpected child element.*:bottom", "unexpected child element.*:diagonal", "element 'border' has invalid child element", "element 'alignment' has invalid child element", "element 'numFmt' has invalid child element", "element 'cellStyle' has invalid child element",
			"element 'cellXfs' has invalid child element", "element 'cellStyleXfs' has invalid child element", "element 'sheetView' has invalid child element", "unexpected child element.*:pageMargins", "unexpected child element.*:sheetFormatPr", "unexpected child element.*:sheetView", "attribute is not declared", "The required attribute .* is missing", "styles\\.xml.*unexpected child element"
		};

		private static readonly List<string> NeverIgnorePatterns = new List<string>
		{
			"pivotCache", "pivotTable", "pivotField", "cacheField", "cacheSource", "cacheRecords", "pivotCacheDefinition", "pivotCacheRecords", "rowItems", "colItems",
			"pageFields", "dataFields", "chartSpace", "chart\\.xml", "plotArea", "workbook\\.xml", "The part .* is missing", "corrupted", "malformed"
		};

		private static readonly List<string> IncompatibleFunctions = new List<string>
		{
			"FILTER", "IMPORTRANGE", "IMPORTDATA", "IMPORTHTML", "IMPORTXML", "GOOGLEFINANCE", "GOOGLETRANSLATE", "IMAGE", "SPARKLINE", "QUERY",
			"ARRAYFORMULA", "UNIQUE", "SORT", "SORTBY", "SEQUENCE", "RANDARRAY", "XLOOKUP", "XMATCH", "LET", "LAMBDA",
			"MAP", "REDUCE", "SCAN", "MAKEARRAY", "BYROW", "BYCOL", "CHOOSECOLS", "CHOOSEROWS", "DROP", "TAKE",
			"EXPAND", "WRAPCOLS", "WRAPROWS", "TOCOL", "TOROW", "VSTACK", "HSTACK", "TEXTSPLIT", "TEXTBEFORE", "TEXTAFTER",
			"VALUETOTEXT", "ARRAYTOTEXT"
		};

		public static int Run(string[] args)
		{
			if (args.Length < 1)
			{
				Console.WriteLine("\nKimiXlsx validate - OpenXML Structure Validator\n================================================\n\nUsage: dotnet run --project KimiXlsx -- validate <file.xlsx> [options]\n\nOptions:\n  --json           Output results as JSON\n  --strict         Fail on ANY error (no whitelist filtering)\n  --lenient        Show ignored errors but still pass if only safe issues\n  --delete-invalid Delete file if validation fails\n  --quiet          Only output errors, no success message\n\nDescription:\n  Validates Excel files against the OpenXML specification (Office 2013).\n\n  By default, known safe openpyxl schema issues are filtered out (whitelist),\n  but PivotTable and Chart structure errors are NEVER ignored.\n\n  Use --strict to disable whitelist filtering and fail on any error.\n  Use --lenient to see what errors were ignored.\n\nExit Codes:\n  0 = Validation passed (or only safe ignored errors)\n  1 = Validation failed (critical errors found)\n  2 = File not found or cannot be opened\n");
				return 1;
			}
			string text = args[0];
			bool num = args.Contains("--json");
			bool strict = args.Contains("--strict");
			bool lenient = args.Contains("--lenient");
			bool flag = args.Contains("--delete-invalid");
			bool quiet = args.Contains("--quiet");
			OpenXmlValidationResult openXmlValidationResult = ValidateOpenXml(text, strict);
			if (num)
			{
				JsonSerializerOptions options = new JsonSerializerOptions
				{
					WriteIndented = true
				};
				Console.WriteLine(JsonSerializer.Serialize(openXmlValidationResult, options));
			}
			else
			{
				PrintReport(openXmlValidationResult, quiet, lenient);
			}
			if (openXmlValidationResult.Status == "pass" || openXmlValidationResult.Status == "pass_with_warnings")
			{
				return 0;
			}
			if (flag && File.Exists(text))
			{
				try
				{
					File.Delete(text);
					Console.WriteLine("\n⛔ DELETED invalid file: " + text);
				}
				catch (Exception ex)
				{
					Console.WriteLine("\n⚠\ufe0f  Could not delete file: " + ex.Message);
				}
			}
			if (openXmlValidationResult.FatalError == null)
			{
				return 1;
			}
			return 2;
		}

		private static bool MatchesAnyPattern(string description, string? path, string? part, List<string> patterns)
		{
			string input = $"{description} {path ?? ""} {part ?? ""}";
			foreach (string pattern in patterns)
			{
				if (Regex.IsMatch(input, pattern, RegexOptions.IgnoreCase))
				{
					return true;
				}
			}
			return false;
		}

		private static (bool isCritical, bool isSafeToIgnore, string? reason) ClassifyError(string description, string? path, string? part)
		{
			if (MatchesAnyPattern(description, path, part, NeverIgnorePatterns))
			{
				return (isCritical: true, isSafeToIgnore: false, reason: null);
			}
			if (MatchesAnyPattern(description, path, part, SafeToIgnorePatterns))
			{
				return (isCritical: false, isSafeToIgnore: true, reason: "Known openpyxl schema ordering issue");
			}
			return (isCritical: false, isSafeToIgnore: false, reason: null);
		}

		private static List<(string RelsFile, string Target, string RelationshipId)> CheckAbsolutePathsInRels(string filePath)
		{
			List<(string, string, string)> list = new List<(string, string, string)>();
			try
			{
				using ZipArchive zipArchive = ZipFile.OpenRead(filePath);
				foreach (ZipArchiveEntry item2 in zipArchive.Entries.Where((ZipArchiveEntry e) => e.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).ToList())
				{
					using Stream stream = item2.Open();
					XDocument xDocument = XDocument.Load(stream);
					XNamespace xNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
					foreach (XElement item3 in xDocument.Descendants(xNamespace + "Relationship"))
					{
						string text = item3.Attribute("Target")?.Value;
						string item = item3.Attribute("Id")?.Value ?? "?";
						if (text != null && text.StartsWith("/"))
						{
							list.Add((item2.FullName, text, item));
							if (list.Count >= 20)
							{
								return list;
							}
						}
					}
				}
			}
			catch
			{
			}
			return list;
		}

		private static List<(string ChartName, string IssueType, string Details)> CheckChartStructureIssues(string filePath)
		{
			List<(string, string, string)> list = new List<(string, string, string)>();
			try
			{
				using ZipArchive zipArchive = ZipFile.OpenRead(filePath);
				foreach (ZipArchiveEntry item in zipArchive.Entries.Where((ZipArchiveEntry e) => e.FullName.Contains("charts/chart") && e.FullName.EndsWith(".xml")).ToList())
				{
					using Stream stream = item.Open();
					XDocument xDocument = XDocument.Load(stream);
					XNamespace xNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
					string name = item.Name;
					foreach (XElement item2 in xDocument.Descendants(xNamespace + "ser").ToList())
					{
						string value = item2.Element(xNamespace + "idx")?.Attribute("val")?.Value ?? "?";
						XElement xElement = item2.Element(xNamespace + "cat");
						int result = 0;
						if (xElement != null)
						{
							XElement? xElement2 = xElement.Element(xNamespace + "strRef");
							XElement xElement3 = xElement.Element(xNamespace + "numRef");
							XElement xElement4 = xElement2?.Element(xNamespace + "strCache") ?? xElement3?.Element(xNamespace + "numCache");
							if (xElement4 != null)
							{
								XElement xElement5 = xElement4.Element(xNamespace + "ptCount");
								if (xElement5 != null)
								{
									int.TryParse(xElement5.Attribute("val")?.Value, out result);
								}
								List<XElement> list2 = xElement4.Elements(xNamespace + "pt").ToList();
								_ = list2.Count;
								foreach (XElement item3 in list2)
								{
									XAttribute xAttribute = item3.Attribute("idx");
									if (xAttribute != null && int.TryParse(xAttribute.Value, out var result2) && result2 >= result && result > 0)
									{
										list.Add((name, "CategoryPointIndexOutOfBounds", $"Series {value}: category point idx={result2} exceeds declared ptCount={result}"));
									}
								}
							}
						}
						XElement xElement6 = item2.Element(xNamespace + "val");
						int result3 = 0;
						if (xElement6 != null)
						{
							XElement xElement7 = xElement6.Element(xNamespace + "numRef")?.Element(xNamespace + "numCache");
							if (xElement7 != null)
							{
								XElement xElement8 = xElement7.Element(xNamespace + "ptCount");
								if (xElement8 != null)
								{
									int.TryParse(xElement8.Attribute("val")?.Value, out result3);
								}
								List<XElement> list3 = xElement7.Elements(xNamespace + "pt").ToList();
								_ = list3.Count;
								foreach (XElement item4 in list3)
								{
									XAttribute xAttribute2 = item4.Attribute("idx");
									if (xAttribute2 != null && int.TryParse(xAttribute2.Value, out var result4) && result4 >= result3 && result3 > 0)
									{
										list.Add((name, "ValuePointIndexOutOfBounds", $"Series {value}: value point idx={result4} exceeds declared ptCount={result3}"));
									}
								}
							}
						}
						if (result > 0 && result3 > 0 && result != result3)
						{
							list.Add((name, "CategoryValueCountMismatch", $"Series {value}: category has {result} points but values has {result3} points"));
						}
					}
					if (list.Count >= 20)
					{
						break;
					}
				}
			}
			catch (Exception ex)
			{
				list.Add(("Unknown", "ValidationError", "Error checking Chart structure: " + ex.Message));
			}
			return list;
		}

		private static List<(string PivotTableName, string IssueType, string Details)> CheckPivotTableIndexBounds(string filePath)
		{
			List<(string, string, string)> list = new List<(string, string, string)>();
			try
			{
				using ZipArchive zipArchive = ZipFile.OpenRead(filePath);
				Dictionary<string, List<int>> dictionary = new Dictionary<string, List<int>>();
				foreach (ZipArchiveEntry item3 in zipArchive.Entries.Where((ZipArchiveEntry e) => e.FullName.Contains("pivotCache/pivotCacheDefinition") && e.FullName.EndsWith(".xml")).ToList())
				{
					using Stream stream = item3.Open();
					XDocument xDocument = XDocument.Load(stream);
					XNamespace xNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
					List<XElement> list2 = xDocument.Descendants(xNamespace + "cacheField").ToList();
					List<int> list3 = new List<int>();
					foreach (XElement item4 in list2)
					{
						XElement xElement = item4.Element(xNamespace + "sharedItems");
						if (xElement != null)
						{
							XAttribute xAttribute = xElement.Attribute("count");
							if (xAttribute != null && int.TryParse(xAttribute.Value, out var result))
							{
								list3.Add(result);
								continue;
							}
							int item = xElement.Elements().Count();
							list3.Add(item);
						}
						else
						{
							list3.Add(0);
						}
					}
					Match match = Regex.Match(item3.FullName, "pivotCacheDefinition(\\d+)\\.xml");
					if (match.Success)
					{
						dictionary[match.Groups[1].Value] = list3;
					}
				}
				foreach (ZipArchiveEntry item5 in zipArchive.Entries.Where((ZipArchiveEntry e) => e.FullName.Contains("pivotTables/pivotTable") && e.FullName.EndsWith(".xml")).ToList())
				{
					using Stream stream2 = item5.Open();
					XDocument xDocument2 = XDocument.Load(stream2);
					XNamespace xNamespace2 = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
					XElement root = xDocument2.Root;
					if (root == null)
					{
						continue;
					}
					string item2 = root.Attribute("name")?.Value ?? item5.Name;
					_ = root.Attribute("cacheId")?.Value;
					List<XElement> list4 = xDocument2.Descendants(xNamespace2 + "pivotField").ToList();
					Dictionary<int, int> dictionary2 = new Dictionary<int, int>();
					for (int num = 0; num < list4.Count; num++)
					{
						XElement xElement2 = list4[num].Element(xNamespace2 + "items");
						if (xElement2 != null)
						{
							XAttribute xAttribute2 = xElement2.Attribute("count");
							if (xAttribute2 != null && int.TryParse(xAttribute2.Value, out var result2))
							{
								dictionary2[num] = result2 - 1;
							}
						}
					}
					XElement xElement3 = xDocument2.Descendants(xNamespace2 + "rowItems").FirstOrDefault();
					if (xElement3 != null)
					{
						string text = xElement3.Attribute("count")?.Value;
						List<XElement> list5 = xElement3.Elements(xNamespace2 + "i").ToList();
						XElement xElement4 = xDocument2.Descendants(xNamespace2 + "rowFields").FirstOrDefault();
						int num2 = -1;
						if (xElement4 != null)
						{
							XElement xElement5 = xElement4.Elements(xNamespace2 + "field").FirstOrDefault();
							if (xElement5 != null)
							{
								XAttribute xAttribute3 = xElement5.Attribute("x");
								if (xAttribute3 != null && int.TryParse(xAttribute3.Value, out var result3))
								{
									num2 = result3;
								}
							}
						}
						foreach (XElement item6 in list5)
						{
							XElement xElement6 = item6.Element(xNamespace2 + "x");
							if (xElement6 != null)
							{
								XAttribute xAttribute4 = xElement6.Attribute("v");
								if (xAttribute4 != null && int.TryParse(xAttribute4.Value, out var result4) && num2 >= 0 && dictionary2.ContainsKey(num2) && result4 > dictionary2[num2])
								{
									list.Add((item2, "RowItemIndexOutOfBounds", $"rowItem references index {result4}, but field[{num2}] only has indices 0-{dictionary2[num2]}"));
								}
							}
						}
						if (text != null && int.TryParse(text, out var result5) && num2 >= 0 && dictionary2.ContainsKey(num2))
						{
							int num3 = dictionary2[num2] + 2;
							if (result5 > num3)
							{
								list.Add((item2, "RowItemsCountMismatch", $"rowItems declares {result5} items, but field[{num2}] only supports up to {num3} items"));
							}
						}
					}
					XElement xElement7 = xDocument2.Descendants(xNamespace2 + "colItems").FirstOrDefault();
					if (xElement7 != null)
					{
						XElement xElement8 = xDocument2.Descendants(xNamespace2 + "colFields").FirstOrDefault();
						int num4 = -1;
						if (xElement8 != null)
						{
							XElement xElement9 = xElement8.Elements(xNamespace2 + "field").FirstOrDefault();
							if (xElement9 != null)
							{
								XAttribute xAttribute5 = xElement9.Attribute("x");
								if (xAttribute5 != null && int.TryParse(xAttribute5.Value, out var result6))
								{
									num4 = result6;
								}
							}
						}
						foreach (XElement item7 in xElement7.Elements(xNamespace2 + "i").ToList())
						{
							XElement xElement10 = item7.Element(xNamespace2 + "x");
							if (xElement10 != null)
							{
								XAttribute xAttribute6 = xElement10.Attribute("v");
								if (xAttribute6 != null && int.TryParse(xAttribute6.Value, out var result7) && num4 >= 0 && dictionary2.ContainsKey(num4) && result7 > dictionary2[num4])
								{
									list.Add((item2, "ColItemIndexOutOfBounds", $"colItem references index {result7}, but field[{num4}] only has indices 0-{dictionary2[num4]}"));
								}
							}
						}
					}
					if (list.Count < 20)
					{
						continue;
					}
					break;
				}
			}
			catch (Exception ex)
			{
				list.Add(("Unknown", "ValidationError", "Error checking PivotTable indices: " + ex.Message));
			}
			return list;
		}

		private static List<(string SheetName, string CellRef, string Function, string Formula)> CheckIncompatibleFormulas(SpreadsheetDocument doc)
		{
			List<(string, string, string, string)> list = new List<(string, string, string, string)>();
			WorkbookPart workbookPart = doc.WorkbookPart;
			if (workbookPart == null)
			{
				return list;
			}
			Sheets sheets = workbookPart.Workbook.Sheets;
			if (sheets == null)
			{
				return list;
			}
			foreach (Sheet item4 in ((OpenXmlElement)sheets).Elements<Sheet>())
			{
				string item = ((OpenXmlComparableSimpleReference<string>)(object)item4.Name)?.Value ?? "Unknown";
				string text = ((OpenXmlComparableSimpleReference<string>)(object)item4.Id)?.Value;
				if (text == null)
				{
					continue;
				}
				OpenXmlPart partById = ((OpenXmlPartContainer)workbookPart).GetPartById(text);
				WorksheetPart val = (WorksheetPart)(object)((partById is WorksheetPart) ? partById : null);
				if (val == null)
				{
					continue;
				}
				SheetData firstChild = ((OpenXmlElement)val.Worksheet).GetFirstChild<SheetData>();
				if (firstChild == null)
				{
					continue;
				}
				foreach (Row item5 in ((OpenXmlElement)firstChild).Elements<Row>())
				{
					foreach (Cell item6 in ((OpenXmlElement)item5).Elements<Cell>())
					{
						CellFormula cellFormula = ((CellType)item6).CellFormula;
						string text2 = ((cellFormula != null) ? ((OpenXmlLeafTextElement)cellFormula).Text : null);
						if (string.IsNullOrEmpty(text2))
						{
							continue;
						}
						string input = text2.ToUpperInvariant();
						foreach (string incompatibleFunction in IncompatibleFunctions)
						{
							string pattern = "\\b" + incompatibleFunction + "\\s*\\(";
							if (Regex.IsMatch(input, pattern, RegexOptions.IgnoreCase))
							{
								string item2 = ((OpenXmlComparableSimpleReference<string>)(object)((CellType)item6).CellReference)?.Value ?? "?";
								string item3 = ((text2.Length > 100) ? (text2.Substring(0, 100) + "...") : text2);
								list.Add((item, item2, incompatibleFunction, item3));
								if (list.Count >= 50)
								{
									return list;
								}
								break;
							}
						}
					}
				}
			}
			return list;
		}

		public static OpenXmlValidationResult ValidateOpenXml(string filePath, bool strict = false)
		{
			//IL_0732: Expected O, but got Unknown
			//IL_0042: Unknown result type (might be due to invalid IL or missing references)
			//IL_010b: Unknown result type (might be due to invalid IL or missing references)
			//IL_0110: Unknown result type (might be due to invalid IL or missing references)
			OpenXmlValidationResult openXmlValidationResult = new OpenXmlValidationResult
			{
				File = Path.GetFileName(filePath)
			};
			if (!File.Exists(filePath))
			{
				openXmlValidationResult.Status = "fatal_error";
				openXmlValidationResult.FatalError = "File not found: " + filePath;
				return openXmlValidationResult;
			}
			try
			{
				SpreadsheetDocument val = SpreadsheetDocument.Open(filePath, false);
				try
				{
					List<ValidationErrorInfo> list = new OpenXmlValidator((FileFormatVersions)4).Validate((OpenXmlPackage)(object)val).ToList();
					List<ValidationErrorInfo> list2 = (strict ? list : list.Where((ValidationErrorInfo e) => (int)e.ErrorType == 0 || (int)e.ErrorType == 1).ToList());
					openXmlValidationResult.TotalErrors = list2.Count;
					List<ValidationIssue> list3 = new List<ValidationIssue>();
					List<ValidationIssue> list4 = new List<ValidationIssue>();
					List<ValidationIssue> list5 = new List<ValidationIssue>();
					foreach (ValidationErrorInfo item18 in list2)
					{
						string description = item18.Description ?? "Unknown error";
						XmlPath path = item18.Path;
						string path2 = ((path != null) ? path.XPath : null);
						OpenXmlPart part = item18.Part;
						string part2 = ((part == null) ? null : part.Uri?.ToString());
						ValidationIssue validationIssue = new ValidationIssue
						{
							ErrorType = ((object)item18.ErrorType/*cast due to .constrained prefix*/).ToString(),
							Description = description,
							Path = path2,
							Part = part2
						};
						if (strict)
						{
							list3.Add(validationIssue);
							continue;
						}
						var (flag, flag2, ignoreReason) = ClassifyError(description, path2, part2);
						if (flag)
						{
							list3.Add(validationIssue);
						}
						else if (flag2)
						{
							validationIssue.Ignored = true;
							validationIssue.IgnoreReason = ignoreReason;
							list4.Add(validationIssue);
						}
						else
						{
							list5.Add(validationIssue);
						}
					}
					openXmlValidationResult.CriticalErrors = list3.Count + list5.Count;
					openXmlValidationResult.IgnoredErrors = list4.Count;
					openXmlValidationResult.Errors = list3.Concat(list5).Take(50).ToList();
					openXmlValidationResult.IgnoredIssues = list4.Take(20).ToList();
					List<ValidationIssue> list6 = list3.Concat(list5).ToList();
					if (list6.Count > 0)
					{
						foreach (IGrouping<string, ValidationIssue> item19 in from e in list6
							group e by e.ErrorType into g
							orderby g.Count() descending
							select g)
						{
							openXmlValidationResult.ErrorsByType[item19.Key] = item19.Count();
						}
					}
					List<(string, string, string, string)> list7 = CheckIncompatibleFormulas(val);
					if (list7.Count > 0)
					{
						foreach (var item20 in list7)
						{
							string item = item20.Item1;
							string item2 = item20.Item2;
							string item3 = item20.Item3;
							string item4 = item20.Item4;
							ValidationIssue item5 = new ValidationIssue
							{
								ErrorType = "IncompatibleFormula",
								Description = "Function '" + item3 + "' is not supported in older Excel versions (pre-365/2021)",
								Path = item + "!" + item2,
								Part = "Formula: " + item4
							};
							openXmlValidationResult.Errors.Add(item5);
						}
						openXmlValidationResult.CriticalErrors += list7.Count;
						if (!openXmlValidationResult.ErrorsByType.ContainsKey("IncompatibleFormula"))
						{
							openXmlValidationResult.ErrorsByType["IncompatibleFormula"] = 0;
						}
						openXmlValidationResult.ErrorsByType["IncompatibleFormula"] += list7.Count;
					}
					List<(string, string, string)> list8 = CheckAbsolutePathsInRels(filePath);
					if (list8.Count > 0)
					{
						foreach (var item21 in list8)
						{
							string item6 = item21.Item1;
							string item7 = item21.Item2;
							string item8 = item21.Item3;
							ValidationIssue item9 = new ValidationIssue
							{
								ErrorType = "AbsolutePathInRels",
								Description = "Absolute path in .rels file will cause MS Excel to fail opening",
								Path = item6 + " (" + item8 + ")",
								Part = "Target=\"" + item7 + "\" should be relative path (without leading '/')"
							};
							openXmlValidationResult.Errors.Add(item9);
						}
						openXmlValidationResult.CriticalErrors += list8.Count;
						openXmlValidationResult.ErrorsByType["AbsolutePathInRels"] = list8.Count;
					}
					List<(string, string, string)> list9 = CheckPivotTableIndexBounds(filePath);
					if (list9.Count > 0)
					{
						foreach (var item22 in list9)
						{
							string item10 = item22.Item1;
							string item11 = item22.Item2;
							string item12 = item22.Item3;
							ValidationIssue item13 = new ValidationIssue
							{
								ErrorType = "PivotTableIndexOutOfBounds",
								Description = "PivotTable '" + item10 + "': " + item11,
								Path = item10,
								Part = item12
							};
							openXmlValidationResult.Errors.Add(item13);
						}
						openXmlValidationResult.CriticalErrors += list9.Count;
						if (!openXmlValidationResult.ErrorsByType.ContainsKey("PivotTableIndexOutOfBounds"))
						{
							openXmlValidationResult.ErrorsByType["PivotTableIndexOutOfBounds"] = 0;
						}
						openXmlValidationResult.ErrorsByType["PivotTableIndexOutOfBounds"] += list9.Count;
					}
					List<(string, string, string)> list10 = CheckChartStructureIssues(filePath);
					if (list10.Count > 0)
					{
						foreach (var item23 in list10)
						{
							string item14 = item23.Item1;
							string item15 = item23.Item2;
							string item16 = item23.Item3;
							ValidationIssue item17 = new ValidationIssue
							{
								ErrorType = "ChartStructureError",
								Description = "Chart '" + item14 + "': " + item15,
								Path = item14,
								Part = item16
							};
							openXmlValidationResult.Errors.Add(item17);
						}
						openXmlValidationResult.CriticalErrors += list10.Count;
						if (!openXmlValidationResult.ErrorsByType.ContainsKey("ChartStructureError"))
						{
							openXmlValidationResult.ErrorsByType["ChartStructureError"] = 0;
						}
						openXmlValidationResult.ErrorsByType["ChartStructureError"] += list10.Count;
					}
					if (list3.Count > 0 || list5.Count > 0 || list7.Count > 0 || list8.Count > 0 || list9.Count > 0 || list10.Count > 0)
					{
						openXmlValidationResult.Status = "failed";
					}
					else if (list4.Count > 0)
					{
						openXmlValidationResult.Status = "pass_with_warnings";
					}
					else
					{
						openXmlValidationResult.Status = "pass";
					}
				}
				finally
				{
					((IDisposable)val)?.Dispose();
				}
			}
			catch (OpenXmlPackageException ex)
			{
				OpenXmlPackageException ex2 = ex;
				openXmlValidationResult.Status = "fatal_error";
				openXmlValidationResult.FatalError = "Cannot open file as OpenXML package: " + ((Exception)(object)ex2).Message;
			}
			catch (InvalidDataException ex3)
			{
				openXmlValidationResult.Status = "fatal_error";
				openXmlValidationResult.FatalError = "File is not a valid ZIP/XLSX archive: " + ex3.Message;
			}
			catch (Exception ex4)
			{
				openXmlValidationResult.Status = "fatal_error";
				openXmlValidationResult.FatalError = "Unexpected error: " + ex4.Message;
			}
			return openXmlValidationResult;
		}

		private static void PrintReport(OpenXmlValidationResult result, bool quiet, bool lenient)
		{
			if (result.FatalError != null)
			{
				Console.WriteLine("\n❌ FATAL ERROR: " + result.FatalError);
				return;
			}
			if (result.Status == "pass")
			{
				if (!quiet)
				{
					Console.WriteLine("\n✅ VALIDATION PASSED: " + result.File);
					Console.WriteLine("   File conforms to OpenXML specification (Office 2013)");
					Console.WriteLine("   Safe to deliver to user.\n");
				}
				return;
			}
			if (result.Status == "pass_with_warnings")
			{
				if (quiet)
				{
					return;
				}
				Console.WriteLine("\n✅ VALIDATION PASSED: " + result.File);
				Console.WriteLine($"   ({result.IgnoredErrors} known safe openpyxl issues were ignored)");
				Console.WriteLine("   Safe to deliver to user.\n");
				if (!lenient || result.IgnoredIssues.Count <= 0)
				{
					return;
				}
				Console.WriteLine("   ℹ\ufe0f  Ignored Issues (known openpyxl schema quirks):");
				foreach (ValidationIssue item in result.IgnoredIssues.Take(10))
				{
					Console.WriteLine("      - " + item.Description);
				}
				if (result.IgnoredErrors > 10)
				{
					Console.WriteLine($"      ... and {result.IgnoredErrors - 10} more ignored issues");
				}
				Console.WriteLine();
				return;
			}
			Console.WriteLine(new string('=', 70));
			Console.WriteLine("❌ OPENXML VALIDATION FAILED");
			Console.WriteLine(new string('=', 70));
			Console.WriteLine("File: " + result.File);
			Console.WriteLine($"Critical Errors: {result.CriticalErrors}");
			if (result.IgnoredErrors > 0)
			{
				Console.WriteLine($"Ignored (safe) Errors: {result.IgnoredErrors}");
			}
			Console.WriteLine();
			if (result.ErrorsByType.Count > 0)
			{
				Console.WriteLine("Errors by Type:");
				foreach (var (value, value2) in result.ErrorsByType)
				{
					Console.WriteLine($"  {value}: {value2}");
				}
				Console.WriteLine();
			}
			Console.WriteLine("Critical Error Details:");
			foreach (ValidationIssue error in result.Errors)
			{
				Console.WriteLine("\n  [" + error.ErrorType + "]");
				Console.WriteLine("  Description: " + error.Description);
				if (!string.IsNullOrEmpty(error.Part))
				{
					Console.WriteLine("  Part: " + error.Part);
				}
				if (!string.IsNullOrEmpty(error.Path))
				{
					Console.WriteLine("  XPath: " + error.Path);
				}
			}
			if (result.CriticalErrors > 50)
			{
				Console.WriteLine($"\n  ... and {result.CriticalErrors - 50} more critical errors");
			}
			if (lenient && result.IgnoredIssues.Count > 0)
			{
				Console.WriteLine("\n--- Ignored Issues (known openpyxl schema quirks) ---");
				foreach (ValidationIssue item2 in result.IgnoredIssues.Take(5))
				{
					Console.WriteLine("  - " + item2.Description);
				}
				if (result.IgnoredErrors > 5)
				{
					Console.WriteLine($"  ... and {result.IgnoredErrors - 5} more ignored issues");
				}
			}
			Console.WriteLine(new string('=', 70));
			Console.WriteLine("⛔ THIS FILE HAS CRITICAL ERRORS");
			Console.WriteLine("   PivotTable/Chart structure errors or unknown issues were found.");
			Console.WriteLine("   You MUST fix these errors before delivering the file.");
			Console.WriteLine(new string('=', 70));
			Console.WriteLine();
		}
	}
}
