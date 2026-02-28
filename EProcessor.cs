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

            string sourceFolder = Path.Combine(basePath, GetConfigValue(configPath, "VBA", "SourceFolder"));
            string destFile = Path.Combine(basePath, GetConfigValue(configPath, "VBA", "BookCPath"));
            string sourceSheetName = GetConfigValue(configPath, "VBA", "SourceSheet");
            string sourceRangeAddress = GetConfigValue(configPath, "VBA", "SourceRange");
            string destSheetName = GetConfigValue(configPath, "VBA", "DestSheet");
            int destStartRow = int.Parse(GetConfigValue(configPath, "VBA", "DestStartRow"));
            int destStartCol = ColumnLetterToNumber(GetConfigValue(configPath, "VBA", "DestStartCol"));

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"ERROR: Source folder not found -> {sourceFolder}");
                return;
            }

            if (!File.Exists(destFile))
            {
                Console.WriteLine($"ERROR: Destination file not found -> {destFile}");
                return;
            }

            int alreadyProcessed = 0;
            if (File.Exists(progressPath))
                alreadyProcessed = int.Parse(File.ReadAllText(progressPath));

            var wbDest = new XLWorkbook(destFile);
            var wsDest = wbDest.Worksheet(destSheetName);

            string[] files = Directory.GetFiles(sourceFolder, "*.xlsx");

            int processedThisRun = 0;

            for (int i = alreadyProcessed; i < files.Length; i++)
            {
                string file = files[i];

                Console.WriteLine($"------------------------------");
                Console.WriteLine($"FILE START : {Path.GetFileName(file)}");

                Workbook workbook = null;

                try
                {
                    workbook = new Workbook();
                    workbook.Open(file);
                    workbook.Calculate();

                    var wsSource = workbook.Worksheets[sourceSheetName];
                    var range = wsSource.Range[sourceRangeAddress];

                    int rows = range.RowCount;
                    int cols = range.ColumnCount;

                    int destRow = destStartRow;
                    while (!wsDest.Row(destRow).IsEmpty())
                        destRow++;

                    for (int r = 0; r < rows; r++)
                    {
                        for (int c = 0; c < cols; c++)
                        {
                            object val = range.Cells[r, c].Value ?? "";

                            if (val is double || val is int || val is decimal)
                                wsDest.Cell(destRow + r, destStartCol + c).Value = Convert.ToDouble(val);
                            else
                                wsDest.Cell(destRow + r, destStartCol + c).Value = val.ToString();
                        }
                    }

                    Console.WriteLine($"Paste completed at Row : {destRow}");
                }
                finally
                {
                    workbook = null;
                }

                processedThisRun++;

                // === 99件到達 ===
                if (processedThisRun >= BatchLimit)
                {
                    wbDest.Save();

                    // 進捗保存
                    File.WriteAllText(progressPath, (i + 1).ToString());

                    Console.WriteLine("=== Batch limit reached. Restarting process... ===");

                    RestartApplication();
                    return;
                }
            }

            // 全件完了
            wbDest.Save();

            if (File.Exists(progressPath))
                File.Delete(progressPath);

            Console.WriteLine("===== ALL FILES PROCESSED =====");
        }

        private static void RestartApplication()
        {
            string exePath = Process.GetCurrentProcess().MainModule.FileName;

            Process.Start(new ProcessStartInfo
            {
                FileName = exePath,
                UseShellExecute = true
            });

            Environment.Exit(0);
        }

        static string GetConfigValue(string configPath, string section, string key)
        {
            string currentSection = "";
            foreach (var lineRaw in File.ReadLines(configPath))
            {
                string line = lineRaw.Trim();

                if (line == "" || line.StartsWith(";") || line.StartsWith("#"))
                    continue;

                if (line.StartsWith("[") && line.EndsWith("]"))
                {
                    currentSection = line.Substring(1, line.Length - 2);
                    continue;
                }

                if (currentSection == section && line.Contains("="))
                {
                    var parts = line.Split('=', 2);
                    if (parts[0].Trim() == key)
                        return parts[1].Trim();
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
