using System;
using System.IO;
using System.Linq;
using System.Globalization;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using CsvHelper;
using CsvHelper.Configuration;
using CsvHelper.Configuration.Attributes;
using ClosedXML.Excel;

namespace CPreparationToMain
{
    public static class AProcessor
    {
        // ===============================
        // CSV レコード定義
        // ===============================
        class CSVRow
        {
            [Name("スタッフコード")]
            public string StaffCode { get; set; } = "";

            [Name("残業希望日")]
            public string DateFull { get; set; } = "";

            [Name("残業希望時刻(至)")]
            public string TimeValue { get; set; } = "";

            [Name("承認状況")]
            public string ApprovalStatus { get; set; } = "";
        }

        // ===============================
        // ファイル単位処理
        // ===============================
        private static bool ProcessOneFile(
            string srcExcelPath,
            string baseDir,
            string outputFolder,
            bool openExcel
        )
        {
            bool modified = false;

            string overDir = Path.Combine(baseDir, "Over");
            string codePath = Path.Combine(baseDir, "Code.xlsx");

            if (!File.Exists(codePath))
                throw new FileNotFoundException($"Code.xlsx が見つかりません: {codePath}");

            // ===============================
            // Code.xlsx 読込
            // ===============================
            var redCodes           = new HashSet<string>();
            var blueBaseCodes      = new HashSet<string>();
            var blueOnlyEmptyCodes = new HashSet<string>();
            var blueForceCodes     = new HashSet<string>();

            using (var wbCode = new XLWorkbook(codePath))
            {
                var ws = wbCode.Worksheet(1);
                foreach (var row in ws.RowsUsed().Skip(1))
                {
                    string a = row.Cell(1).GetString().Trim();
                    string b = row.Cell(2).GetString().Trim();
                    string c = row.Cell(3).GetString().Trim();
                    string d = row.Cell(4).GetString().Trim();

                    if (!string.IsNullOrEmpty(a)) redCodes.Add(a);
                    if (!string.IsNullOrEmpty(b)) blueBaseCodes.Add(b);
                    if (!string.IsNullOrEmpty(c)) blueOnlyEmptyCodes.Add(c);
                    if (!string.IsNullOrEmpty(d)) blueForceCodes.Add(d);
                }
            }

            // ===============================
            // CSV 読込
            // ===============================
            List<CSVRow> csvRecords = new();
            if (Directory.Exists(overDir))
            {
                var csvFiles = Directory.GetFiles(overDir, "*.csv");
                if (csvFiles.Length > 0)
                {
                    using var reader = new StreamReader(csvFiles[0]);
                    using var csv = new CsvReader(reader, new CsvConfiguration(CultureInfo.InvariantCulture)
                    {
                        HeaderValidated = null,
                        MissingFieldFound = null
                    });
                    csvRecords = csv.GetRecords<CSVRow>().ToList();
                }
            }

            // ===============================
            // Excel 編集
            // ===============================
            using (var wb = new XLWorkbook(srcExcelPath))
            {
                var ws = wb.Worksheet(1);
                string fileID = ws.Cell("C4").GetString().Trim();

                int lastRow = ws.Column("A").CellsUsed()
                    .FirstOrDefault(c => c.GetString().Trim() == "合計")
                    ?.Address.RowNumber - 1 ?? 41;

                for (int r = 11; r <= lastRow; r++)
                {
                    var bCell = ws.Cell(r, "B");
                    var dCell = ws.Cell(r, "D");
                    var eCell = ws.Cell(r, "E");
                    var fCell = ws.Cell(r, "F");
                    var iCell = ws.Cell(r, "I");

                    string bVal = bCell.GetString().Trim();
                    string iVal = iCell.GetString().Trim();

                    bool dEmpty = dCell.IsEmpty();
                    bool eEmpty = eCell.IsEmpty();

                    // 赤
                    if (!string.IsNullOrEmpty(iVal) &&
                        redCodes.Contains(iVal) &&
                        (bVal == "有休" || bVal == "特休" || bVal == "BD"))
                    {
                        bCell.Style.Fill.BackgroundColor = XLColor.Red;
                        iCell.Style.Fill.BackgroundColor = XLColor.Red;
                        modified = true;
                    }

                    // 青（基本）
                    if (!string.IsNullOrEmpty(iVal) &&
                        blueBaseCodes.Contains(iVal) &&
                        (dEmpty || eEmpty))
                    {
                        dCell.Style.Fill.BackgroundColor = XLColor.Blue;
                        eCell.Style.Fill.BackgroundColor = XLColor.Blue;
                        modified = true;
                    }

                    // 青（C列：両方空のみ）
                    if (!string.IsNullOrEmpty(iVal) &&
                        blueOnlyEmptyCodes.Contains(iVal) &&
                        dEmpty && eEmpty)
                    {
                        dCell.Style.Fill.BackgroundColor = XLColor.Blue;
                        eCell.Style.Fill.BackgroundColor = XLColor.Blue;
                        modified = true;
                    }

                    // 青（D列：どちらかに値）
                    if (!string.IsNullOrEmpty(iVal) &&
                        blueForceCodes.Contains(iVal) &&
                        (!dEmpty || !eEmpty))
                    {
                        dCell.Style.Fill.BackgroundColor = XLColor.Blue;
                        eCell.Style.Fill.BackgroundColor = XLColor.Blue;
                        modified = true;
                    }

                    // 黄色（休憩）
                    if (!dEmpty && !eEmpty && fCell.IsEmpty())
                    {
                        if (TimeSpan.TryParse(dCell.GetString(), out var d)
                            && TimeSpan.TryParse(eCell.GetString(), out var e))
                        {
                            if ((e - d) > TimeSpan.FromHours(6)
                                || (e < new TimeSpan(12, 0, 0) && d > new TimeSpan(13, 0, 0)))
                            {
                                fCell.Style.Fill.BackgroundColor = XLColor.Yellow;
                                modified = true;
                            }
                        }
                    }
                }

                // CSV 転記
                foreach (var rec in csvRecords)
                {
                    if (rec.ApprovalStatus.Trim() == "却下") continue;
                    if (!srcExcelPath.Contains(rec.StaffCode) && fileID != rec.StaffCode) continue;

                    string datePart = DateTime.Parse(rec.DateFull).ToString("M/d");

                    // 診断ログ（既存処理には影響させない）
                    string debugPath = Path.Combine(
                        AppContext.BaseDirectory,
                        "DateDebug.txt"
                    );

                    string targetDay = datePart.Split('/')[1];

                    for (int r = 11; r <= 41; r++)
                    {
                        var aCell = ws.Cell(r, "A");


                        string excelDay = aCell.GetString().Split('/')[1].Split('(')[0];

                        if (!int.TryParse(excelDay, out int day) ||
                            day != int.Parse(targetDay))
                        {
                            continue;
                        }                        
                        
                        var kCell = ws.Cell(r, "K");
                        var hCell = ws.Cell(r, "H");

                        if (hCell.IsEmpty()
                            && TimeSpan.TryParse(rec.TimeValue, out var ts))
                        {
                            kCell.Value = ts;
                            kCell.Style.NumberFormat.Format = "[h]:mm";
                            modified = true;
                        }
                        break;
                    }
                }

                // ===============================
                // 保存（処理の有無に関わらず）
                // ===============================
                string savePath = Path.Combine(outputFolder, Path.GetFileName(srcExcelPath));
                wb.SaveAs(savePath);

                // ===============================
                // 処理したファイルのみ開く
                // ===============================
                if (modified && openExcel)
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = savePath,
                        UseShellExecute = true
                    });
                }
            }

            return modified;
        }

        // ===============================
        // C から呼ばれる統一エントリ
        // ===============================
        public static void Run(
            string inputFolder,
            string outputFolder,
            int runMode,
            int maxParallel
        )
        {
            if (!Directory.Exists(inputFolder))
                throw new DirectoryNotFoundException(inputFolder);
            if (!Directory.Exists(outputFolder))
                throw new DirectoryNotFoundException(outputFolder);

            var excelFiles = Directory.GetFiles(inputFolder, "*.xlsx");

            foreach (var file in excelFiles)
            {
                bool openExcel = runMode == 1 || runMode == 2;

                ProcessOneFile(
                    srcExcelPath: file,
                    baseDir: AppContext.BaseDirectory,
                    outputFolder: outputFolder,
                    openExcel: openExcel
                );
            }
        }
    }
}
