using System;
using System.IO;
using Aspose.Cells;

namespace BatchXlsToJson
{
    class Program
    {
        /// <summary>
        /// Batch converts all *.xls files in a folder to individual JSON files.
        /// Usage: BatchXlsToJson.exe <inputFolder> <outputFolder>
        /// If arguments are omitted, defaults are "InputXls" and "OutputJson" relative to the executable directory.
        /// </summary>
        static void Main(string[] args)
        {
            // Resolve input and output folders
            string exeDir = AppDomain.CurrentDomain.BaseDirectory;
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(exeDir, "InputXls");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(exeDir, "OutputJson");

            // Validate input folder
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist -> {inputFolder}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Get all .xls files (Excel 97‑2003) in the input folder (non‑recursive)
            string[] xlsFiles = Directory.GetFiles(inputFolder, "*.xls", SearchOption.TopDirectoryOnly);

            if (xlsFiles.Length == 0)
            {
                Console.WriteLine($"No .xls files found in {inputFolder}");
                return;
            }

            Console.WriteLine($"Found {xlsFiles.Length} .xls file(s). Starting conversion...");

            foreach (string xlsPath in xlsFiles)
            {
                // Guard against missing files (unlikely but safe)
                if (!File.Exists(xlsPath))
                {
                    Console.WriteLine($"File not found: {xlsPath}");
                    continue;
                }

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(xlsPath);

                    // Prepare JSON output path
                    string jsonFileName = Path.GetFileNameWithoutExtension(xlsPath) + ".json";
                    string jsonPath = Path.Combine(outputFolder, jsonFileName);

                    // Save the workbook as JSON
                    workbook.Save(jsonPath, SaveFormat.Json);

                    Console.WriteLine($"Successfully converted: {Path.GetFileName(xlsPath)} -> {jsonFileName}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to convert {Path.GetFileName(xlsPath)}. Error: {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}