using System;
using System.IO;
using System.Text;
using GrapeCity.Documents.Excel;

namespace EProcessorLib
{
    public static class EProcessor
    {
        public static void Run()
        {
            string basePath = AppContext.BaseDirectory;

            string configPath =
                Path.Combine(basePath, "config.txt");

            string logPath =
                Path.Combine(basePath, "calculation_order_test.txt");

            string sourceFolder =
                Path.Combine(
                    basePath,
                    GetConfigValue(
                        configPath,
                        "VBA",
                        "SourceFolder"));

            string sourceSheetName =
                GetConfigValue(
                    configPath,
                    "VBA",
                    "SourceSheet");

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine(
                    $"ERROR: Source folder not found -> {sourceFolder}");

                return;
            }

            string[] files =
                Directory.GetFiles(
                    sourceFolder,
                    "*.xlsx");

            TextWriter originalOut = Console.Out;

            using (var logWriter =
                new StreamWriter(
                    logPath,
                    false,
                    new UTF8Encoding(false)))
            using (var teeWriter =
                new TeeTextWriter(
                    originalOut,
                    logWriter))
            {
                Console.SetOut(teeWriter);

                try
                {
                    Console.WriteLine(
                        "========================================");

                    Console.WriteLine(
                        " CALCULATION ORDER DIAGNOSTIC");

                    Console.WriteLine(
                        "========================================");

                    Console.WriteLine();

                    Console.WriteLine(
                        $"SourceFolder : {sourceFolder}");

                    Console.WriteLine(
                        $"SourceSheet  : {sourceSheetName}");

                    Console.WriteLine();

                    foreach (string file in files)
                    {
                        RunSingleFile(
                            file,
                            sourceSheetName);
                    }

                    Console.WriteLine();

                    Console.WriteLine(
                        "========================================");

                    Console.WriteLine(
                        " TEST FINISHED");

                    Console.WriteLine(
                        "========================================");
                }
                finally
                {
                    Console.SetOut(originalOut);
                }
            }
        }

        private static void RunSingleFile(
            string file,
            string sourceSheetName)
        {
            Console.WriteLine();
            Console.WriteLine(
                "========================================");

            Console.WriteLine(
                $"FILE : {Path.GetFileName(file)}");

            Console.WriteLine(
                "========================================");

            Workbook workbook = null;

            try
            {
                // ========================================
                // 1. OPEN
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "1. OPEN");

                Console.WriteLine(
                    "----------------------------------------");

                workbook = new Workbook();

                workbook.Open(file);

                Console.WriteLine(
                    "Workbook opened.");

                var ws =
                    workbook.Worksheets[sourceSheetName];

                Console.WriteLine(
                    $"Worksheet : {sourceSheetName}");

                // ========================================
                // 2. OPEN直後
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "2. IMMEDIATELY AFTER OPEN");

                Console.WriteLine(
                    "----------------------------------------");

                PrintState(
                    ws,
                    "AFTER OPEN");

                // ========================================
                // 3. T52だけ読む
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "3. READ T52 ONLY");

                Console.WriteLine(
                    "----------------------------------------");

                object t52 =
                    ws.Range["T52"].Value;

                Console.WriteLine(
                    $"T52 direct read : {FormatValue(t52)}");

                PrintState(
                    ws,
                    "AFTER T52 READ");

                // ========================================
                // 4. T51だけ読む
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "4. READ T51 ONLY");

                Console.WriteLine(
                    "----------------------------------------");

                object t51 =
                    ws.Range["T51"].Value;

                Console.WriteLine(
                    $"T51 direct read : {FormatValue(t51)}");

                PrintState(
                    ws,
                    "AFTER T51 READ");

                // ========================================
                // 5. R51を読む
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "5. READ R51");

                Console.WriteLine(
                    "----------------------------------------");

                object r51 =
                    ws.Range["R51"].Value;

                Console.WriteLine(
                    $"R51 direct read : {FormatValue(r51)}");

                PrintState(
                    ws,
                    "AFTER R51 READ");

                // ========================================
                // 6. R53を読む
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "6. READ R53");

                Console.WriteLine(
                    "----------------------------------------");

                object r53 =
                    ws.Range["R53"].Value;

                Console.WriteLine(
                    $"R53 direct read : {FormatValue(r53)}");

                PrintState(
                    ws,
                    "AFTER R53 READ");

                // ========================================
                // 7. E58を読む
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "7. READ E58");

                Console.WriteLine(
                    "----------------------------------------");

                object e58 =
                    ws.Range["E58"].Value;

                Console.WriteLine(
                    $"E58 direct read : {FormatValue(e58)}");

                PrintState(
                    ws,
                    "AFTER E58 READ");

                // ========================================
                // 8. H70を読む
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "8. READ H70");

                Console.WriteLine(
                    "----------------------------------------");

                object h70 =
                    ws.Range["H70"].Value;

                Console.WriteLine(
                    $"H70 direct read : {FormatValue(h70)}");

                PrintState(
                    ws,
                    "AFTER H70 READ");

                // ========================================
                // 9. AI70を読む
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "9. READ AI70");

                Console.WriteLine(
                    "----------------------------------------");

                object ai70 =
                    ws.Range["AI70"].Value;

                Console.WriteLine(
                    $"AI70 direct read : {FormatValue(ai70)}");

                PrintState(
                    ws,
                    "AFTER AI70 READ");

                // ========================================
                // 10. workbook.Calculate()
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "10. CALL workbook.Calculate()");

                Console.WriteLine(
                    "----------------------------------------");

                workbook.Calculate();

                Console.WriteLine(
                    "Calculate completed.");

                // ========================================
                // 11. Calculate後
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "11. AFTER workbook.Calculate()");

                Console.WriteLine(
                    "----------------------------------------");

                PrintState(
                    ws,
                    "AFTER CALCULATE");

                // ========================================
                // 12. AI70を再度読む
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "12. READ AI70 AGAIN");

                Console.WriteLine(
                    "----------------------------------------");

                object ai70AfterCalculate =
                    ws.Range["AI70"].Value;

                Console.WriteLine(
                    $"AI70 after Calculate : " +
                    $"{FormatValue(ai70AfterCalculate)}");

                // ========================================
                // 13. 最終状態
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "13. FINAL COMPLETE STATE");

                Console.WriteLine(
                    "----------------------------------------");

                PrintState(
                    ws,
                    "FINAL");

                // ========================================
                // 14. 最終サマリー
                // ========================================

                Console.WriteLine();
                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    "14. SUMMARY");

                Console.WriteLine(
                    "----------------------------------------");

                Console.WriteLine(
                    $"T51  : {FormatValue(ws.Range["T51"].Value)}");

                Console.WriteLine(
                    $"T52  : {FormatValue(ws.Range["T52"].Value)}");

                Console.WriteLine(
                    $"R51  : {FormatValue(ws.Range["R51"].Value)}");

                Console.WriteLine(
                    $"R53  : {FormatValue(ws.Range["R53"].Value)}");

                Console.WriteLine(
                    $"E58  : {FormatValue(ws.Range["E58"].Value)}");

                Console.WriteLine(
                    $"H70  : {FormatValue(ws.Range["H70"].Value)}");

                Console.WriteLine(
                    $"AI70 : {FormatValue(ws.Range["AI70"].Value)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine();
                Console.WriteLine(
                    "!!! ERROR !!!");

                Console.WriteLine(
                    ex.ToString());
            }
            finally
            {
                workbook = null;
            }
        }

        // ============================================
        // 各セルの状態を表示
        // ============================================

        private static void PrintState(
            IWorksheet ws,
            string label)
        {
            Console.WriteLine();
            Console.WriteLine(
                $"[{label}]");

            PrintCell(ws, "T51");
            PrintCell(ws, "T52");
            PrintCell(ws, "R51");
            PrintCell(ws, "R53");
            PrintCell(ws, "E58");
            PrintCell(ws, "H70");
            PrintCell(ws, "AI70");
        }

        // ============================================
        // 1セルの詳細表示
        // ============================================

        private static void PrintCell(
            IWorksheet ws,
            string address)
        {
            var cell =
                ws.Range[address];

            object value = null;

            try
            {
                value =
                    cell.Value;
            }
            catch (Exception ex)
            {
                Console.WriteLine(
                    $"[{address}] Value ERROR : " +
                    $"{ex.Message}");

                return;
            }

            string formula = "";
            string formula2 = "";

            try
            {
                formula =
                    cell.Formula ?? "";
            }
            catch
            {
            }

            try
            {
                formula2 =
                    cell.Formula2 ?? "";
            }
            catch
            {
            }

            bool hasFormula = false;
            bool hasArray = false;

            try
            {
                hasFormula =
                    cell.HasFormula;
            }
            catch
            {
            }

            try
            {
                hasArray =
                    cell.HasArray;
            }
            catch
            {
            }

            Console.WriteLine(
                $"[{address}]");

            Console.WriteLine(
                $"  Value      : {FormatValue(value)}");

            Console.WriteLine(
                $"  Formula    : {formula}");

            Console.WriteLine(
                $"  Formula2   : {formula2}");

            Console.WriteLine(
                $"  HasFormula : {hasFormula}");

            Console.WriteLine(
                $"  HasArray   : {hasArray}");
        }

        // ============================================
        // Valueの表示用
        // ============================================

        private static string FormatValue(
            object value)
        {
            if (value == null)
                return "<null>";

            return
                $"{value} [Type={value.GetType().Name}]";
        }

        // ============================================
        // config.txt 読み込み
        // ============================================

        private static string GetConfigValue(
            string configPath,
            string section,
            string key)
        {
            string currentSection = "";

            foreach (string lineRaw
                in File.ReadLines(configPath))
            {
                string line =
                    lineRaw.Trim();

                if (line == "")
                    continue;

                if (line.StartsWith(";"))
                    continue;

                if (line.StartsWith("#"))
                    continue;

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
                    string[] parts =
                        line.Split(
                            '=',
                            2);

                    if (parts[0].Trim() == key)
                    {
                        return parts[1].Trim();
                    }
                }
            }

            return "";
        }
    }

    // ================================================
    // コンソール出力とログファイルへの同時出力
    // ================================================

    public sealed class TeeTextWriter : TextWriter
    {
        private readonly TextWriter _writer1;
        private readonly TextWriter _writer2;

        public TeeTextWriter(
            TextWriter writer1,
            TextWriter writer2)
        {
            _writer1 = writer1;
            _writer2 = writer2;
        }

        public override Encoding Encoding
        {
            get
            {
                return _writer1.Encoding;
            }
        }

        public override void Write(
            char value)
        {
            _writer1.Write(value);
            _writer2.Write(value);
        }

        public override void Write(
            string value)
        {
            _writer1.Write(value);
            _writer2.Write(value);
        }

        public override void WriteLine(
            string value)
        {
            _writer1.WriteLine(value);
            _writer2.WriteLine(value);
        }

        public override void Flush()
        {
            _writer1.Flush();
            _writer2.Flush();
        }
    }
}