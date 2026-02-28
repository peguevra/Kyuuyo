using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using System.Collections.Generic;

namespace CPreparationToMain
{
    public static class F2Processor
    {
        public static void Execute()
        {
            try
            {
                Console.WriteLine("=== F2 START ===");

                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string configPath = Path.Combine(baseDir, "config.txt");

                // --------------------------------------------------
                // config[F2] 読み込み
                // --------------------------------------------------
                string folderPath = ReadConfigValue("F2", "InputFolderA", configPath);
                string sheetName = ReadConfigValue("F2", "TargetSheet", configPath);
                int startRow = int.Parse(ReadConfigValue("F2", "StartRow", configPath));
                string idColLetter = ReadConfigValue("F2", "IdCol", configPath);

                if (!Directory.Exists(folderPath))
                {
                    Console.WriteLine("指定フォルダが存在しません");
                    return;
                }

                string filePath = GetSingleExcelFile(folderPath);
                if (filePath == null) return;

                // --------------------------------------------------
                // Code.xlsx の E列から ID セット取得
                // --------------------------------------------------
                string codePath = Path.Combine(baseDir, "Code.xlsx");

                if (!File.Exists(codePath))
                {
                    Console.WriteLine("Code.xlsx が見つかりません");
                    return;
                }

                var activeIdSet = new HashSet<string>();

                using (var codeWb = new XLWorkbook(codePath))
                {
                    var codeWs = codeWb.Worksheet(1); // 1枚目

                    var lastUsed = codeWs.LastRowUsed();
                    if (lastUsed != null)
                    {
                        int codeLastRow = lastUsed.RowNumber();
                        int codeCol = XLHelper.GetColumnNumberFromLetter("E");

                        for (int i = 1; i <= codeLastRow; i++)
                        {
                            string id = codeWs.Cell(i, codeCol).GetString().Trim();
                            if (!string.IsNullOrEmpty(id))
                                activeIdSet.Add(id);
                        }
                    }
                }

                // --------------------------------------------------
                // 対象ブック処理
                // --------------------------------------------------
                using (var wb = new XLWorkbook(filePath))
                {
                    var ws = wb.Worksheet(sheetName);

                    int idCol = XLHelper.GetColumnNumberFromLetter(idColLetter);

                    var lastRowUsed = ws.LastRowUsed();
                    if (lastRowUsed == null)
                    {
                        Console.WriteLine("データが存在しません");
                        return;
                    }

                    int lastRow = lastRowUsed.RowNumber();
                    int lastCol = ws.Row(startRow).LastCellUsed().Address.ColumnNumber;

                    int groupStart = startRow;
                    string currentId = ws.Cell(startRow, idCol).GetString();

                    for (int r = startRow + 1; r <= lastRow + 1; r++)
                    {
                        string rowId = (r <= lastRow)
                            ? ws.Cell(r, idCol).GetString()
                            : "<END>";

                        if (rowId != currentId)
                        {
                            int groupEnd = r - 1;
                            var groupRows = Enumerable
                                .Range(groupStart, groupEnd - groupStart + 1)
                                .ToList();

                            // ------------------------------------------
                            // グループ内セル単位比較
                            // ------------------------------------------
                            for (int c = 1; c <= lastCol; c++)
                            {
                                var cellValues = new Dictionary<int, string>();

                                foreach (var row in groupRows)
                                {
                                    var cell = ws.Cell(row, c);

                                    // 色クリア
                                    cell.Style.Fill.BackgroundColor = XLColor.NoColor;

                                    string value = cell.GetString().Trim();
                                    cellValues[row] = value;
                                }

                                bool applyIdCheck = (c == 6); // F列のみ

                                for (int i = 0; i < groupRows.Count - 1; i++)
                                {
                                    for (int j = i + 1; j < groupRows.Count; j++)
                                    {
                                        int row1 = groupRows[i];
                                        int row2 = groupRows[j];

                                        if (IsDifferent(cellValues[row1], cellValues[row2]))
                                        {
                                            if (applyIdCheck)
                                            {
                                                string id1 = ws.Cell(row1, 1).GetString();
                                                string id2 = ws.Cell(row2, 1).GetString();

                                                if (activeIdSet.Contains(id1) &&
                                                    activeIdSet.Contains(id2))
                                                {
                                                    ColorCell(ws, row1, c);
                                                    ColorCell(ws, row2, c);
                                                }
                                            }
                                            else
                                            {
                                                ColorCell(ws, row1, c);
                                                ColorCell(ws, row2, c);
                                            }
                                        }
                                    }
                                }
                            }

                            groupStart = r;
                            currentId = rowId;
                        }
                    }

                    wb.Save();
                }

                Console.WriteLine("=== F2 END ===");
            }
            catch (Exception ex)
            {
                Console.WriteLine("F2 ERR: " + ex.Message);
            }
        }

        // --------------------------------------------------
        // 色付け
        // --------------------------------------------------
        private static void ColorCell(IXLWorksheet ws, int row, int col)
        {
            ws.Cell(row, col).Style.Fill.BackgroundColor =
                XLColor.FromArgb(198, 239, 206);
        }

        // --------------------------------------------------
        // 値比較（0 と空白は同一扱い）
        // --------------------------------------------------
        private static bool IsDifferent(string v1, string v2)
        {
            if ((v1 == "" && v2 == "0") ||
                (v1 == "0" && v2 == ""))
                return false;

            return v1 != v2;
        }

        // --------------------------------------------------
        // config 読み取り
        // --------------------------------------------------
        private static string ReadConfigValue(string section, string key, string path)
        {
            string currentSection = "";

            foreach (var raw in File.ReadAllLines(path))
            {
                var line = raw.Trim();

                if (string.IsNullOrWhiteSpace(line)) continue;
                if (line.StartsWith("#") || line.StartsWith(";")) continue;

                if (line.StartsWith("[") && line.EndsWith("]"))
                {
                    currentSection = line.Substring(1, line.Length - 2);
                    continue;
                }

                if (currentSection == section)
                {
                    int p = line.IndexOf('=');
                    if (p > 0)
                    {
                        var k = line.Substring(0, p).Trim();
                        if (k == key)
                            return line.Substring(p + 1).Trim();
                    }
                }
            }

            return "";
        }

        // --------------------------------------------------
        // フォルダ内Excel1つ取得
        // --------------------------------------------------
        private static string GetSingleExcelFile(string folderPath)
        {
            var files = Directory.GetFiles(folderPath, "*.xls*");

            if (files.Length == 0)
            {
                Console.WriteLine("Excelファイルが見つかりません");
                return null;
            }
            if (files.Length > 1)
            {
                Console.WriteLine("Excelファイルが複数存在します");
                return null;
            }

            return files[0];
        }
    }
}
