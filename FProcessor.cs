using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;

namespace CPreparationToMain
{
    public static class FProcessor
    {
        public static void Execute()
        {
            try
            {
                Console.WriteLine("=== Ctenkisaikomi START ===");

                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string configPath = Path.Combine(baseDir, "config.txt");

                if (!File.Exists(configPath))
                {
                    Console.WriteLine("config.txt が見つかりません");
                    return;
                }

                // -------------------------------
                // config 読み込み
                // -------------------------------
                string folderA = ReadConfigValue("F", "InputFolderA", configPath);
                string folderB = ReadConfigValue("F", "InputFolderB", configPath);
                string sheetAName = ReadConfigValue("F", "SheetA", configPath);
                string sheetBName = ReadConfigValue("F", "SheetB", configPath);
                int startRow = int.Parse(ReadConfigValue("F", "StartRow", configPath));
                string idCol = ReadConfigValue("F", "IdColumn", configPath);

                Console.WriteLine($"folderA={folderA}");
                Console.WriteLine($"folderB={folderB}");

                if (!Directory.Exists(folderA) || !Directory.Exists(folderB))
                {
                    Console.WriteLine("フォルダが存在しません");
                    return;
                }

                string? pathA = GetSingleExcelFile(folderA);
                string? pathB = GetSingleExcelFile(folderB);

                if (pathA is null || pathB is null)
                    return;
                // -------------------------------
                // Excel 処理
                // -------------------------------
                using (var wbA = new XLWorkbook(pathA))
                using (var wbB = new XLWorkbook(pathB))
                {
                    var wsA = wbA.Worksheet(sheetAName);
                    var wsB = wbB.Worksheet(sheetBName);

                    int idColumnNumber = XLHelper.GetColumnNumberFromLetter(idCol);

                    var lastUsedRowA = wsA.LastRowUsed();
                    var lastUsedRowB = wsB.LastRowUsed();

                    if (lastUsedRowA is null || lastUsedRowB is null)
                    {
                        Console.WriteLine("処理対象のワークシートにデータがありません。");
                        return;
                    }

                    int lastRowA = lastUsedRowA.RowNumber();
                    int lastRowB = lastUsedRowB.RowNumber();
                    
                    for (int i = startRow; i <= lastRowB; i++)
                    {
                        string idToFind = wsB.Cell(i, idColumnNumber).GetString().Trim();
                        bool foundMatch = false;

                        Console.WriteLine($"---- B row={i} ID=[{idToFind}]");

                        for (int j = startRow; j <= lastRowA; j++)
                        {
                            if (wsA.Cell(j, idColumnNumber).GetString().Trim() == idToFind)
                            {
                                Console.WriteLine($" MATCH at A row={j}");

                                wsA.Row(j + 1).InsertRowsAbove(1);

                                var sourceRow = wsB.Row(i);
                                var targetRow = wsA.Row(j + 1);

                                sourceRow.CopyTo(targetRow);
                                targetRow.Cells().Style.NumberFormat.Format = "General";

                                lastRowA++;
                                foundMatch = true;
                                break;
                            }
                        }

                        if (!foundMatch)
                        {
                            int newRow = lastRowA + 1;

                            Console.WriteLine($" APPEND at A row={newRow}");

                            wsB.Row(i).CopyTo(wsA.Row(newRow));
                            wsA.Row(newRow).Cells().Style.NumberFormat.Format = "General";

                            lastRowA = newRow;
                        }
                    }

                    // 全体書式クリア（値は保持）
                    var used = wsA.RangeUsed();
                   if (used != null)
                    {
                        used.Clear(XLClearOptions.AllFormats);
                        used.Style.NumberFormat.Format = "General";
                    }

                    wbA.Save();
                }

                Console.WriteLine("=== Ctenkisaikomi END ===");
            }
            catch (Exception ex)
            {
                Console.WriteLine("ERR: " + ex.Message);
            }
        }

        // ======================================================
        // config 読み取り
        // ======================================================
        private static string ReadConfigValue(string section, string key, string configPath)
        {
            string currentSection = "";

            foreach (var raw in File.ReadAllLines(configPath))
            {
                string line = raw.Trim();

                if (string.IsNullOrWhiteSpace(line)) continue;
                if (line.StartsWith(";") || line.StartsWith("#")) continue;

                if (line.StartsWith("[") && line.EndsWith("]"))
                {
                    currentSection = line.Substring(1, line.Length - 2).Trim();
                    continue;
                }

                if (string.Equals(currentSection, section, StringComparison.OrdinalIgnoreCase))
                {
                    int p = line.IndexOf('=');
                    if (p > 0)
                    {
                        string k = line.Substring(0, p).Trim();
                        if (string.Equals(k, key, StringComparison.OrdinalIgnoreCase))
                        {
                            return line.Substring(p + 1).Trim();
                        }
                    }
                }
            }

            return "";
        }

        // ======================================================
        // フォルダ内Excel1つ取得
        // ======================================================
        private static string? GetSingleExcelFile(string folderPath)
        {
            var files = Directory.GetFiles(folderPath, "*.xls*");

            if (files.Length == 0)
            {
                Console.WriteLine("Excel ファイルが見つかりません: " + folderPath);
                return null;
            }

            if (files.Length > 1)
            {
                Console.WriteLine("Excel ファイルが複数存在します: " + folderPath);
                return null;
            }

            return files[0];
        } 
   }
}
