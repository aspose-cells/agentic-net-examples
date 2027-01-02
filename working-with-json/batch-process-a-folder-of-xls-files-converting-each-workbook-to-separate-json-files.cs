using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace BatchXlsToJson
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects two optional command‑line arguments:
        ///   1. Input folder containing *.xls files.
        ///   2. Output folder where JSON files will be written.
        /// If arguments are omitted, the current directory is used for both input and output.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Resolve input and output directories
                string inputFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();
                string outputFolder = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "JsonOutput");

                if (!Directory.Exists(inputFolder))
                {
                    Console.Error.WriteLine($"Input folder does not exist: {inputFolder}");
                    return;
                }

                // Ensure the output directory exists
                Directory.CreateDirectory(outputFolder);

                // Get all .xls files (including .xlsx if you want to extend)
                string[] xlsFiles = Directory.GetFiles(inputFolder, "*.xls", SearchOption.TopDirectoryOnly);

                if (xlsFiles.Length == 0)
                {
                    Console.WriteLine($"No .xls files found in folder: {inputFolder}");
                    return;
                }

                Console.WriteLine($"Found {xlsFiles.Length} .xls file(s) in \"{inputFolder}\".");
                Console.WriteLine($"JSON files will be written to \"{outputFolder}\".");

                foreach (string xlsPath in xlsFiles)
                {
                    try
                    {
                        // Verify the file exists before loading
                        if (!File.Exists(xlsPath))
                        {
                            Console.Error.WriteLine($"File not found: {xlsPath}");
                            continue;
                        }

                        // Load the workbook
                        Workbook workbook = new Workbook(xlsPath);

                        // Determine output JSON file name (same base name, .json extension)
                        string jsonFileName = Path.GetFileNameWithoutExtension(xlsPath) + ".json";
                        string jsonPath = Path.Combine(outputFolder, jsonFileName);

                        // Export the used range of the first worksheet to JSON
                        Worksheet sheet = workbook.Worksheets[0];
                        Aspose.Cells.Range usedRange = sheet.Cells.MaxDisplayRange;

                        // Configure JSON export options
                        JsonSaveOptions jsonOptions = new JsonSaveOptions
                        {
                            ExportEmptyCells = true,
                            HasHeaderRow = true
                        };

                        // Get JSON string
                        string jsonContent = JsonUtility.ExportRangeToJson(usedRange, jsonOptions);

                        // Write JSON to file
                        File.WriteAllText(jsonPath, jsonContent);

                        Console.WriteLine($"Successfully converted \"{Path.GetFileName(xlsPath)}\" to \"{jsonFileName}\".");
                    }
                    catch (Exception exFile)
                    {
                        Console.Error.WriteLine($"Error processing file \"{xlsPath}\": {exFile.Message}");
                    }
                }

                Console.WriteLine("Batch conversion completed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Fatal error: {ex.Message}");
            }
        }
    }
}