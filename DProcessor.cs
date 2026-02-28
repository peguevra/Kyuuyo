using System;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using ClosedXML.Excel;

namespace CPreparationToMain
{
    public static class DProcessor
    {
        public static void Run(
            string sourceFolder,
            string templateFolder,
            string outputFolder,
            int maxParallel
        )
        {
            Directory.CreateDirectory(outputFolder);

            // =====================================================
            // テンプレート取得（1件限定）
            // =====================================================
            var templates = Directory.GetFiles(templateFolder, "*.xlsx");

            if (templates.Length == 0)
                throw new Exception("D: テンプレートが存在しません");

            if (templates.Length > 1)
                throw new Exception("D: テンプレートが複数存在します");

            string templatePath = templates[0];

            // =====================================================
            // 処理対象ファイル取得
            // =====================================================
            var files = Directory.GetFiles(sourceFolder, "*.xlsx");

            if (files.Length == 0)
            {
                Console.WriteLine("D: 処理対象ファイルがありません");
                return;
            }

            var options = new ParallelOptions
            {
                MaxDegreeOfParallelism = maxParallel
            };

            Console.WriteLine($"D: files={files.Length}, parallel={maxParallel}");

            // =====================================================
            // 並列転記処理（B の処理をそのまま）
            // =====================================================
            Parallel.ForEach(files, options, srcFile =>
            {
                try
                {
                    string fileName = Path.GetFileName(srcFile);
                    string outPath  = Path.Combine(outputFolder, fileName);

                    Console.WriteLine($"D START: {fileName}");

                    // テンプレート複製（B と同じ）
                    File.Copy(templatePath, outPath, overwrite: true);

                    using var srcWb  = new XLWorkbook(srcFile);
                    using var destWb = new XLWorkbook(outPath);

                    destWb.CalculateMode = XLCalculateMode.Auto;
                    destWb.FullCalculationOnLoad = true;

                    var srcWs  = srcWb.Worksheet(1);
                    var destWs = destWb.Worksheet(1);

                    // ★ B で動いていた処理を一切変更せず使用
                    srcWs.Range("A1:O42")
                         .CopyTo(destWs.Range("B1:P42"));

                    destWb.Save();

                    Console.WriteLine($"D OK   : {fileName}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"D NG   : {Path.GetFileName(srcFile)}");
                    Console.WriteLine($"         {ex.Message}");
                }
            });
        }
    }
}
