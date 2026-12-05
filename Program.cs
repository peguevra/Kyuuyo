using System;
using System.IO;
using System.Collections.Generic;
using System.Diagnostics;

// FProcessor を参照


namespace CPreparationToMain
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                string baseDir = AppContext.BaseDirectory;
                string configPath = Path.Combine(baseDir, "config.txt");

                if (!File.Exists(configPath))
                {
                    Console.WriteLine("config.txt が見つかりません");
                    return;
                }

                var config = LoadConfig(configPath);

                Console.WriteLine("===== C START =====");

                // =====================================================
                // F / F2 実行制御（最優先）
                // =====================================================
                int fRunMode = GetInt(config, "F_RunMode", 0);
                int f2RunMode = GetInt(config, "F2_RunMode", 0);

                // -------------------------------
                // F 単独実行
                // -------------------------------
                if (fRunMode == 1)
                {
                    Console.WriteLine("F のみ実行モード (C#版)");

                    FProcessor.Execute();

                    Console.WriteLine("F 実行完了");
                    Console.WriteLine("===== C END =====");
                    Console.WriteLine("Enterキーで終了");
                    Console.ReadLine();
                    return;
                }
                else
                {
                    Console.WriteLine("F はスキップされます");
                }

                // -------------------------------
                // F2 単独実行
                // -------------------------------
                if (f2RunMode == 1)
                {
                    Console.WriteLine("F2 のみ実行モード (C#版)");

                    F2Processor.Execute();

                    Console.WriteLine("F2 実行完了");
                    Console.WriteLine("===== C END =====");
                    Console.WriteLine("Enterキーで終了");
                    Console.ReadLine();
                    return;
                }
                else
                {
                    Console.WriteLine("F2 はスキップされます");
                }



                // =====================================================
                // E 設定
                // =====================================================
                int eRunMode = GetInt(config, "E_RunMode", 0);

                // =====================================================
                // A / D 設定（既存そのまま）
                // =====================================================
                string inputFolder  = ResolvePath(baseDir, config, "InputFolder");
                string outputFolder = ResolvePath(baseDir, config, "OutputFolder");

                int runMode     = GetInt(config, "RunMode", 1);
                int dRunMode    = GetInt(config, "D_RunMode", 1);
                int dMaxParallel= GetInt(config, "D_MaxParallel", 1);

                string dSourceFolder = ResolvePath(baseDir, config, "D_SourceFolder");
                string dOutputFolder = ResolvePath(baseDir, config, "D_OutputFolder");

                // =====================================================
                // A2 実行設定
                // =====================================================
                int a2RunMode = GetInt(config, "A2_RunMode", 0);

             　 // =====================================================
                // E 実行（GcExcel版）
                // =====================================================
                if (eRunMode == 1)
                {
                    Console.WriteLine("E のみ実行モード (C#版)");

                    EProcessorLib.EProcessor.Run();

                    Console.WriteLine("E のみ実行完了");
                    Console.WriteLine("===== C END =====");
                    Console.ReadLine();
                    return;
                }
                else
                {
                    Console.WriteLine("E 処理はスキップされます");
                }

                // =====================================================
                // A 実行
                // =====================================================
                if (runMode == 1)
                {
                    Console.WriteLine("A 処理開始");

                    AProcessor.Run(
                        inputFolder,
                        outputFolder,
                        runMode,
                        maxParallel: 1
                    );

                    Console.WriteLine("A 処理完了");
                }
                else
                {
                    Console.WriteLine("A 処理は RunMode=0 のためスキップされます");
                }

                // =====================================================
                // A2 実行
                // =====================================================
                if (a2RunMode == 1)
                {
                    Console.WriteLine("A2 処理開始");

                    string a2SourceFolder = Path.Combine(baseDir, "HitsujigumoWorkFile");
                    string a2OutputFolder = Path.Combine(baseDir, "output5");
                    string a2ConfigFile   = Path.Combine(a2SourceFolder, "Config.xlsx");

                    if (!File.Exists(a2ConfigFile))
                    {
                        Console.WriteLine("A2用 Config.xlsx が見つかりません。A2 処理はスキップされます");
                    }
                    else
                    {
                        var processor = new A2Processor(a2SourceFolder, a2OutputFolder, a2ConfigFile);
                        processor.Process();
                    }

                    Console.WriteLine("A2 処理完了");
                }
                else
                {
                    Console.WriteLine("A2 処理は A2_RunMode=0 のためスキップされます");
                }

                // =====================================================
                // D 実行
                // =====================================================
                if (dRunMode == 2 || dRunMode == 3)
                {
                    Console.WriteLine("D 処理開始");

                    DProcessor.Run(
                        sourceFolder: dSourceFolder,
                        templateFolder: dOutputFolder,
                        outputFolder: dOutputFolder,
                        maxParallel: dMaxParallel
                    );

                    Console.WriteLine("D 処理完了");
                }

                Console.WriteLine("===== C END =====");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"致命的エラー: {ex.Message}");
            }

            Console.WriteLine("Enterキーで終了");
            Console.ReadLine();
        }

        // =====================================================
        // config 読み取り関連
        // =====================================================
        static Dictionary<string, string> LoadConfig(string path)
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            foreach (var line in File.ReadAllLines(path))
            {
                var trimmed = line.Trim();
                if (string.IsNullOrEmpty(trimmed)) continue;
                if (trimmed.StartsWith("#")) continue;
                if (trimmed.StartsWith("[")) continue; // セクション行は無視

                var parts = trimmed.Split('=', 2);
                if (parts.Length != 2) continue;

                dict[parts[0].Trim()] = parts[1].Trim();
            }

            return dict;
        }

        static string ResolvePath(string baseDir, Dictionary<string, string> config, string key)
        {
            if (!config.TryGetValue(key, out string? value) || value is null)
                throw new Exception($"config に {key} が定義されていません");

            return Path.GetFullPath(Path.Combine(baseDir, value));
        }

        static int GetInt(Dictionary<string, string> config, string key, int defaultValue)
        {
            if (!config.TryGetValue(key, out string? value) || value is null)
                return defaultValue;

            return int.TryParse(value, out int result)
                ? result
                : defaultValue;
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
