using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;
using AsposeRange = Aspose.Cells.Range;

namespace CsvToJsonConverter
{
    class Program
    {
        static void Main(string[] args)
        {
            const string csvFilePath = "input.csv";
            const string jsonOutputPath = "output.json";

            // Verify that the CSV file exists.
            if (!File.Exists(csvFilePath))
            {
                Console.Error.WriteLine($"Error: CSV file not found at path \"{csvFilePath}\".");
                return;
            }

            try
            {
                // Load the CSV file into a Workbook.
                Workbook workbook = new Workbook(csvFilePath);

                // Get the first worksheet (CSV data is loaded into the first sheet).
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Determine the used range of the worksheet.
                int maxRow = cells.MaxDataRow;          // zero‑based index of the last row with data
                int maxColumn = cells.MaxDataColumn;    // zero‑based index of the last column with data

                // Create a range that covers all populated cells.
                AsposeRange dataRange = cells.CreateRange(0, 0, maxRow + 1, maxColumn + 1);

                // Configure JSON export options.
                JsonSaveOptions jsonOptions = new JsonSaveOptions
                {
                    HasHeaderRow = true,      // First row contains column headers.
                    ExportEmptyCells = true   // Export empty cells as null.
                };

                // Export the range to a JSON string.
                string jsonResult = JsonUtility.ExportRangeToJson(dataRange, jsonOptions);

                // Output the JSON to console.
                Console.WriteLine("=== JSON Output ===");
                Console.WriteLine(jsonResult);
                Console.WriteLine("===================");

                // Ensure the output directory exists.
                try
                {
                    string outputDir = Path.GetDirectoryName(Path.GetFullPath(jsonOutputPath));
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the JSON string to a file.
                    File.WriteAllText(jsonOutputPath, jsonResult);
                    Console.WriteLine($"JSON has been saved to \"{jsonOutputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Failed to write JSON to file:");
                    Console.Error.WriteLine(ex.Message);
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them.
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}