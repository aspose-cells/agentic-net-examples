using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;
using Aspose.Cells.Saving;

namespace JsonToCsvWithSemicolon
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Path to the input JSON file.
        ///   2. Path to the output CSV file.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: JsonToCsvWithSemicolon <inputJsonPath> <outputCsvPath>");
                return;
            }

            string jsonPath = args[0];
            string csvPath = args[1];

            if (!File.Exists(jsonPath))
            {
                Console.WriteLine($"Error: JSON file not found at '{jsonPath}'.");
                return;
            }

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(csvPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Read JSON content
                string jsonContent = File.ReadAllText(jsonPath);

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure JsonLayoutOptions for importing JSON
                JsonLayoutOptions jsonOptions = new JsonLayoutOptions
                {
                    // Process arrays as tables so the resulting CSV has a tabular structure
                    ArrayAsTable = true,
                    // Convert numeric strings and date strings to proper Excel types
                    ConvertNumericOrDate = true
                };

                // Import JSON data into the worksheet starting at cell A1 (row 0, column 0)
                JsonUtility.ImportData(jsonContent, worksheet.Cells, 0, 0, jsonOptions);

                // Prepare TXT save options with semicolon as the delimiter (CSV is a type of TXT)
                TxtSaveOptions txtOptions = new TxtSaveOptions
                {
                    Separator = ';' // Use semicolon as field separator
                };

                // Save the workbook as CSV using the defined options
                workbook.Save(csvPath, txtOptions);

                Console.WriteLine($"JSON data successfully converted to CSV with ';' delimiter at '{csvPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}