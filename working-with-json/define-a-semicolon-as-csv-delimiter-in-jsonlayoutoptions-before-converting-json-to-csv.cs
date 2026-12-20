// Title: Convert JSON data to a semicolon‑delimited CSV file using Aspose.Cells JsonLayoutOptions and TxtSaveOptions in C#
// Common Searches: C# Aspose.Cells set semicolon as CSV separator when exporting JSON | How to use JsonLayoutOptions with TxtSaveOptions to create CSV with ';' delimiter | Import JSON array as table and save as CSV with custom field separator in Aspose.Cells | Aspose.Cells convert JSON file to CSV using semicolon delimiter in .NET | Configure TxtSaveOptions.Separator for semicolon in JSON to CSV conversion
// Tags: Aspose.Cells JsonLayoutOptions CSV export | C# TxtSaveOptions semicolon delimiter | JSON array to CSV Aspose.Cells | custom field separator CSV Aspose.Cells | convert JSON to CSV with custom delimiter .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Utility;
using Aspose.Cells.Saving;

namespace JsonToCsvWithSemicolonDelimiter
{
    // The example reads a JSON file, configures JsonLayoutOptions (including ArrayAsTable and type conversion), imports the data into a worksheet, sets TxtSaveOptions.Separator to ';' to define a semicolon field delimiter, and saves the workbook as a CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input JSON and output CSV
            string jsonFilePath = "input.json";
            string csvFilePath = "output.csv";

            // Verify that the JSON file exists
            if (!File.Exists(jsonFilePath))
            {
                Console.WriteLine($"Error: JSON file not found at '{jsonFilePath}'.");
                return;
            }

            try
            {
                // Read the entire JSON content
                string jsonContent = File.ReadAllText(jsonFilePath);

                // Create a new workbook (in-memory)
                Workbook workbook = new Workbook();

                // Get the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure JsonLayoutOptions
                JsonLayoutOptions jsonOptions = new JsonLayoutOptions
                {
                    // Process JSON arrays as tables so that each element becomes a row
                    ArrayAsTable = true,

                    // Convert numeric and date strings to proper Excel types
                    ConvertNumericOrDate = true,

                    // Define date and number formats if needed
                    DateFormat = "yyyy-MM-dd",
                    NumberFormat = "#,##0.00"
                };

                // Import JSON data into the worksheet starting at cell A1 (row 0, column 0)
                JsonUtility.ImportData(jsonContent, worksheet.Cells, 0, 0, jsonOptions);

                // Prepare TXT save options with semicolon as the delimiter (used for CSV)
                TxtSaveOptions txtOptions = new TxtSaveOptions
                {
                    Separator = ';' // Set field separator to semicolon
                };

                // Save the workbook as CSV using the defined options
                workbook.Save(csvFilePath, txtOptions);

                Console.WriteLine("JSON has been successfully converted to CSV with ';' delimiter.");
                Console.WriteLine($"Output file: {Path.GetFullPath(csvFilePath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
