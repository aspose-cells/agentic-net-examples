using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace CsvToJsonDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Loads a CSV file into a Workbook, then converts the data to JSON using Aspose.Cells JsonUtility.
        /// </summary>
        /// <param name="args">Command‑line arguments.
        /// args[0] – path to the source CSV file (required).
        /// args[1] – optional path for the output JSON file.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: CsvToJsonDemo <csvFilePath> [outputJsonPath]");
                return;
            }

            string csvPath = args[0];
            string jsonOutputPath = args.Length > 1 ? args[1] : string.Empty;

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
                return;
            }

            try
            {
                // Load CSV into a Workbook.
                Workbook workbook = new Workbook(csvPath);

                // Access the first worksheet (CSV data is loaded into the first sheet).
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the used range of cells.
                // MaxDisplayRange returns the smallest range that contains all non‑empty cells.
                Aspose.Cells.Range usedRange = worksheet.Cells.MaxDisplayRange;

                // Prepare JSON export options.
                JsonSaveOptions jsonOptions = new JsonSaveOptions
                {
                    // Export empty cells as null (optional, adjust as needed)
                    ExportEmptyCells = true,
                    // Treat the first row as header titles (optional)
                    HasHeaderRow = true,
                    // Indent the output for readability (4 spaces)
                    Indent = "    "
                };

                // Convert the range to a JSON string.
                string jsonResult = JsonUtility.ExportRangeToJson(usedRange, jsonOptions);

                // Output the JSON to console.
                Console.WriteLine("=== JSON Output ===");
                Console.WriteLine(jsonResult);

                // If an output path was supplied, write the JSON to a file.
                if (!string.IsNullOrWhiteSpace(jsonOutputPath))
                {
                    try
                    {
                        string directory = Path.GetDirectoryName(jsonOutputPath);
                        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                        {
                            Directory.CreateDirectory(directory);
                        }

                        File.WriteAllText(jsonOutputPath, jsonResult);
                        Console.WriteLine($"JSON has been saved to '{jsonOutputPath}'.");
                    }
                    catch (Exception writeEx)
                    {
                        Console.WriteLine("Failed to write JSON to file:");
                        Console.WriteLine(writeEx.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}