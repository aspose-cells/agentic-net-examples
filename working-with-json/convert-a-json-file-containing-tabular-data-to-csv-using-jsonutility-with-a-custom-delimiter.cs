using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace JsonToCsvConverter
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects two command‑line arguments:
        /// 1. Path to the input JSON file.
        /// 2. Desired path for the output CSV file.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: JsonToCsvConverter <inputJsonPath> <outputCsvPath>");
                return;
            }

            string jsonPath = args[0];
            string csvPath = args[1];

            // Verify that the JSON file exists
            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"Error: JSON file not found at '{jsonPath}'.");
                return;
            }

            // Ensure the output directory exists to avoid FileNotFoundException on save
            try
            {
                string outputDir = Path.GetDirectoryName(csvPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(ex.Message);
                return;
            }

            try
            {
                // Read the entire JSON content
                string jsonContent = File.ReadAllText(jsonPath, Encoding.UTF8);

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure JSON import options
                JsonLayoutOptions jsonOptions = new JsonLayoutOptions
                {
                    // Treat JSON arrays as tables so that each element becomes a row
                    ArrayAsTable = true
                };

                // Import JSON data into the worksheet starting at cell A1 (row 0, column 0)
                JsonUtility.ImportData(jsonContent, worksheet.Cells, 0, 0, jsonOptions);

                // Prepare TXT save options (used for CSV) with a custom delimiter
                TxtSaveOptions txtOptions = new TxtSaveOptions
                {
                    Separator = '|',                     // Custom delimiter
                    Encoding = Encoding.UTF8,
                    // IncludeHeaders = true; // Uncomment if header row is required
                };

                // Save the workbook as CSV using the custom delimiter
                workbook.Save(csvPath, txtOptions);

                Console.WriteLine($"Successfully converted '{jsonPath}' to CSV with custom delimiter.");
                Console.WriteLine($"CSV file saved at: {csvPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}