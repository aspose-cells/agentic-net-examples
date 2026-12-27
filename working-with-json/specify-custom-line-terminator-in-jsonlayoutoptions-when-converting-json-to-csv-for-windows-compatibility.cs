using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;
using Aspose.Cells.Saving;

namespace JsonToCsvWithCustomLineTerminator
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Path to the source JSON file.
        ///   2. Path to the destination CSV file.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: JsonToCsvWithCustomLineTerminator <inputJsonPath> <outputCsvPath>");
                return;
            }

            string jsonPath = args[0];
            string csvPath = args[1];

            // Verify input JSON file exists
            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"Error: JSON file not found at '{jsonPath}'.");
                return;
            }

            // Ensure output directory exists to avoid FileNotFoundException on save
            try
            {
                string outputDir = Path.GetDirectoryName(csvPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load JSON content
                // ------------------------------------------------------------
                string jsonContent = File.ReadAllText(jsonPath);

                // ------------------------------------------------------------
                // 2. Prepare JsonLayoutOptions for import
                // ------------------------------------------------------------
                JsonLayoutOptions jsonOptions = new JsonLayoutOptions
                {
                    // Process arrays as tables so the resulting CSV has a tabular layout
                    ArrayAsTable = true,

                    // Convert numeric strings and date strings to proper types
                    ConvertNumericOrDate = true,

                    // Optional: set date and number formats if needed
                    DateFormat = "yyyy-MM-dd",
                    NumberFormat = "#,##0.00"
                };

                // ------------------------------------------------------------
                // 3. Import JSON into a new workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Import starting at cell A1 (row 0, column 0)
                JsonUtility.ImportData(jsonContent, sheet.Cells, 0, 0, jsonOptions);

                // ------------------------------------------------------------
                // 4. Configure CSV save options (default Windows CRLF line endings are used)
                // ------------------------------------------------------------
                TxtSaveOptions csvOptions = new TxtSaveOptions
                {
                    // Keep the default comma separator; change if required
                    Separator = ','
                    // Note: ExportEmptyCells and custom line terminator are not supported in this version
                };

                // ------------------------------------------------------------
                // 5. Save the workbook as CSV using the configured options
                // ------------------------------------------------------------
                workbook.Save(csvPath, csvOptions);

                Console.WriteLine("Successfully converted JSON to CSV.");
                Console.WriteLine($"Input JSON : {jsonPath}");
                Console.WriteLine($"Output CSV : {csvPath}");
                Console.WriteLine("Line terminator used: default CRLF (\"\\r\\n\")");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}