using System;
using System.IO;
using System.Diagnostics;
using GrapeCity.Documents.Excel;
using ClosedXML.Excel;

namespace EProcessorLib
{
    public static class EProcessor
    {
        private const int BatchLimit = 99;

        public static void Run()
        {
            string basePath = AppContext.BaseDirectory;
            string configPath = Path.Combine(basePath, "config.txt");
            string progressPath = Path.Combine(basePath, "progress.txt");

            string sourceFolder = Path.Combine(
                basePath,
                GetConfigValue(configPath, "VBA", "SourceFolder"));

            string destFile = Path.Combine(
                basePath,
                GetConfigValue(configPath, "VBA", "BookCPath"));

            string sourceSheetName =
                GetConfigValue(configPath, "VBA", "SourceSheet");

            string sourceRangeAddress =
                GetConfigValue(configPath, "VBA", "SourceRange");

            string destSheetName =
                GetConfigValue(configPath, "VBA", "DestSheet");

            int destStartRow =
                int.Parse(GetConfigValue(
                    configPath,
                    "VBA",
                    "DestStartRow"));

            int destStartCol =
                ColumnLetterToNumber(
                    GetConfigValue(
                        configPath,
                        "VBA",
                        "DestStartCol"));

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine(
                    $"ERROR: Source folder not found -> {sourceFolder}");
                return;
            }

            if (!File.Exists(destFile))
            {
                Console.WriteLine(
                    $"ERROR: Destination file not found -> {destFile}");
                return;
            }

            int alreadyProcessed = 0;

            if (File.Exists(progressPath))
            {
                alreadyProcessed =
                    int.Parse(File.ReadAllText(progressPath));
            }

            var wbDest = new XLWorkbook(destFile);
            var wsDest = wbDest.Worksheet(destSheetName);

            string[] files =
                Directory.GetFiles(sourceFolder, "*.xlsx");

            int processedThisRun = 0;

            for (int i = alreadyProcessed; i < files.Length; i++)
            {
                string file = files[i];

                Console.WriteLine("------------------------------");
                Console.WriteLine(
                    $"FILE START : {Path.GetFileName(file)}");

                Workbook? workbook = null;

                try
                {
                    workbook = new Workbook();

                    workbook.Open(file);

                    // ==========================================
                    // 通常の計算
                    // ==========================================
                    workbook.Calculate();

                    workbook.WaitForCalculationToFinish();

                    // ==========================================
                    // A対処
                    // 転記直前にもう一度計算
                    // ==========================================
                    workbook.Calculate();

                    workbook.WaitForCalculationToFinish();

                    var wsSource =
                        workbook.Worksheets[sourceSheetName];

                    // ==========================================
                    // B対処
                    // 最終結果セルを明示的に再計算対象にする
                    // ==========================================
                    Console.WriteLine(
                        "=== B: Marking result cells dirty ===");

                    var ai70 = wsSource.Range["AI70"];
                    var bi70 = wsSource.Range["BI70"];

                    ai70.Dirty();
                    bi70.Dirty();

                    ai70.Calculate();
                    bi70.Calculate();

                    workbook.Calculate();

                    workbook.WaitForCalculationToFinish();

                    ai70.Calculate();
                    bi70.Calculate();

                    // ==========================================
                    // 計算結果の診断
                    // ==========================================
                    Console.WriteLine(
                        "=== CALCULATION DIAGNOSTIC ===");

                    PrintCellInfo(wsSource, "T52");
                    PrintCellInfo(wsSource, "R53");
                    PrintCellInfo(wsSource, "E58");
                    PrintCellInfo(wsSource, "H70");
                    PrintCellInfo(wsSource, "AI70");
                    PrintCellInfo(wsSource, "BI70");

                    Console.WriteLine(
                        "=== END DIAGNOSTIC ===");

                    // ==========================================
                    // 転記処理
                    // ==========================================
                    var range =
                        wsSource.Range[sourceRangeAddress];

                    int rows = range.RowCount;
                    int cols = range.ColumnCount;

                    int destRow = destStartRow;

                    while (!wsDest.Row(destRow).IsEmpty())
                        destRow++;

                    for (int r = 0; r < rows; r++)
                    {
                        for (int c = 0; c < cols; c++)
                        {
                            object? val =
                                range.Cells[r, c].Value ?? "";

                            if (val is double ||
                                val is int ||
                                val is decimal)
                            {
                                wsDest.Cell(
                                    destRow + r,
                                    destStartCol + c
                                ).Value =
                                    Convert.ToDouble(val);
                            }
                            else
                            {
                                wsDest.Cell(
                                    destRow + r,
                                    destStartCol + c
                                ).Value =
                                    val.ToString();
                            }
                        }
                    }

                    Console.WriteLine(
                        $"Paste completed at Row : {destRow}");
                }
                finally
                {
                    workbook = null;
                }

                processedThisRun++;

                if (processedThisRun >= BatchLimit)
                {
                    wbDest.Save();

                    File.WriteAllText(
                        progressPath,
                        (i + 1).ToString());

                    Console.WriteLine(
                        "=== Batch limit reached. Restarting process... ===");

                    RestartApplication();

                    return;
                }
            }

            wbDest.Save();

            if (File.Exists(progressPath))
                File.Delete(progressPath);

            Console.WriteLine(
                "===== ALL FILES PROCESSED =====");
        }

        // ==========================================================
        // セルのFormulaとValueを表示
        // ==========================================================
        private static void PrintCellInfo(
            IWorksheet worksheet,
            string address)
        {
            var cell = worksheet.Range[address];

            Console.WriteLine(
                $"{address} | Formula={cell.Formula} | Value={cell.Value}");
        }

        private static void RestartApplication()
        {
            string exePath =
                Process.GetCurrentProcess()
                    .MainModule!
                    .FileName;

            Process.Start(
                new ProcessStartInfo
                {
                    FileName = exePath,
                    UseShellExecute = true
                });

            Environment.Exit(0);
        }

        static string GetConfigValue(
            string configPath,
            string section,
            string key)
        {
            string currentSection = "";

            foreach (var lineRaw in File.ReadLines(configPath))
            {
                string line = lineRaw.Trim();

                if (line == "" ||
                    line.StartsWith(";") ||
                    line.StartsWith("#"))
                {
                    continue;
                }

                if (line.StartsWith("[") &&
                    line.EndsWith("]"))
                {
                    currentSection =
                        line.Substring(
                            1,
                            line.Length - 2);

                    continue;
                }

                if (currentSection == section &&
                    line.Contains("="))
                {
                    var parts =
                        line.Split('=', 2);

                    if (parts[0].Trim() == key)
                    {
                        return parts[1].Trim();
                    }
                }
            }

            return "";
        }

        static int ColumnLetterToNumber(string col)
        {
            int sum = 0;

            foreach (char c in col.ToUpper())
            {
                sum *= 26;
                sum += (c - 'A' + 1);
            }

            return sum;
        }
    }
}