using System;
using System.Collections.Generic;
using System.IO;
using ClosedXML.Excel;

namespace CPreparationToMain
{
    public class A2Processor
    {
        private readonly string sourceFilePath;
        private readonly string outputFolder;
        private readonly string configFilePath;
        private readonly string templateFileName = "B1.xlsx";

        public A2Processor(string sourceFolder, string outputFolder, string configFilePath)
        {
            // source.xlsx 固定
            this.sourceFilePath = Path.Combine(sourceFolder, "source.xlsx");
            this.outputFolder = outputFolder;
            this.configFilePath = configFilePath;
        }

        public void Process()
        {
            // 出力フォルダ存在チェック
            if (!Directory.Exists(outputFolder))
            {
                Directory.CreateDirectory(outputFolder);
            }

            string templateFilePath = Path.Combine(outputFolder, templateFileName);
            if (!File.Exists(templateFilePath))
            {
                Console.WriteLine($"テンプレートファイルが見つかりません: {templateFilePath}");
                return;
            }

            // Config.xlsxから職員情報を読み込む
            var nameCodeMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase); 
            var nameCategoryMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            using (var configWb = new XLWorkbook(configFilePath))
            {
                var ws = configWb.Worksheet(1);
                var lastUsedRow = ws.LastRowUsed();

                if (lastUsedRow is null)
                {
                    Console.WriteLine("Config.xlsx のワークシートにデータがありません。");
                    return;
                }

                int lastRow = lastUsedRow.RowNumber();                
                for (int i = 1; i <= lastRow; i++)
                {
                    string name = ws.Cell(i, "A").GetString().Trim();
                    string code = ws.Cell(i, "B").GetString().Trim();
                    string category = ws.Cell(i, "C").GetString().Trim();

                    if (!string.IsNullOrEmpty(name))
                    {
                        if (!string.IsNullOrEmpty(code)) nameCodeMap[name] = code;
                        if (!string.IsNullOrEmpty(category)) nameCategoryMap[name] = category;
                    }
                }
            }

            // source.xlsx を読み込み
            if (!File.Exists(sourceFilePath))
            {
                Console.WriteLine($"source.xlsx が見つかりません: {sourceFilePath}");
                return;
            }

            using (var sourceWb = new XLWorkbook(sourceFilePath))
            {
                var sourceWs = sourceWb.Worksheet(1); // Sheet1固定
                int rowCounter = 12;
                
                var lastUsedRowSource = sourceWs.LastRowUsed();

                if (lastUsedRowSource is null)
                {
                    Console.WriteLine("処理対象のワークシートにデータがありません。");
                    return;
                }

                int lastRowSource = lastUsedRowSource.RowNumber();

                while (rowCounter <= lastRowSource)
                {
                    string employeeNameRaw = sourceWs.Cell(rowCounter, "C").GetString();
                    string employeeName = employeeNameRaw.Trim();

                    if (string.IsNullOrEmpty(employeeName))
                    {
                        rowCounter += 3;
                        continue;
                    }

                    if (!nameCodeMap.TryGetValue(employeeName, out string? employeeCode)
                        || string.IsNullOrEmpty(employeeCode))
                    {
                        Console.WriteLine($"職員名がConfig.xlsxに見つかりません（違う名前？）: '{employeeName}'");
                        rowCounter += 3;
                        continue;
                    }

                    nameCategoryMap.TryGetValue(employeeName, out string? employeeCategory);
                    employeeCategory ??= "";

                    string newFileName = Path.Combine(outputFolder, $"{employeeCode}{employeeName}.xlsx");
                    File.Copy(templateFilePath, newFileName, true);

                    using (var newWb = new XLWorkbook(newFileName))
                    {
                        var newWs = newWb.Worksheet(1);

                        // 基本情報
                        newWs.Range("A1:O1").Merge().Value = sourceWs.Name;
                        newWs.Range("A1").Style.Alignment.Horizontal = ClosedXML.Excel.XLAlignmentHorizontalValues.Center;

                        newWs.Range("A4:B4").Merge().Value = employeeName;
                        newWs.Range("A4").Style.Alignment.Horizontal = ClosedXML.Excel.XLAlignmentHorizontalValues.Center;

                        newWs.Range("C4:D4").Merge().Value = employeeCode;
                        newWs.Range("C4").Style.Alignment.Horizontal = ClosedXML.Excel.XLAlignmentHorizontalValues.Center;

                        newWs.Range("H4:I4").Merge().Value = employeeCategory;
                        newWs.Range("H4").Style.Alignment.Horizontal = ClosedXML.Excel.XLAlignmentHorizontalValues.Center;

                        // 勤務種類転記（J列→AN列）
                        int targetRow = 11;
                        for (int col = 10; col <= 40; col++)
                        {
                            string val = sourceWs.Cell(rowCounter, col).GetString();
                            if (!string.IsNullOrEmpty(val) && targetRow <= 42)
                            {
                                newWs.Cell(targetRow, "I").Value = val;
                                targetRow++;
                            }
                        }

                        // 休暇種類転記（3行下）
                        for (int col = 10; col <= 40; col++)
                        {
                            string val = sourceWs.Cell(rowCounter + 2, col).GetString();
                            int vacationTargetRow = col + 1;
                            if (!string.IsNullOrEmpty(val) && vacationTargetRow <= 42)
                            {
                                newWs.Cell(vacationTargetRow, "C").Value = val;
                            }
                        }

                        newWb.Save();
                    }

                    rowCounter += 3;
                }
            }

            Console.WriteLine("A2処理完了");
        }
    }
}
