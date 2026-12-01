// Title: Generate Windows-compatible CSV with CRLF line endings from JSON using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells how to export JSON data to CSV with Windows line breaks | set CSV line separator to CRLF when saving workbook using Aspose.Cells | import JSON array as table and save as CSV using Aspose.Cells TxtSaveOptions | default line terminator for CSV in Aspose.Cells on Windows .NET | convert JSON file to CSV with UTF-8 encoding and CRLF line endings Aspose.Cells
// Tags: Aspose.Cells CSV line ending configuration | JsonLayoutOptions import JSON as table | TxtSaveOptions CSV export settings C# | Windows CRLF CSV generation Aspose.Cells | C# JSON to CSV conversion Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Utility;
using Aspose.Cells.Saving;

namespace AsposeCellsJsonToCsv
{
    // The example reads a JSON file, configures JsonLayoutOptions (ArrayAsTable, ConvertNumericOrDate) to import the data into a workbook, sets TxtSaveOptions with a comma separator and UTF-8 encoding, relies on the default Windows CRLF line terminator, and saves the workbook as a CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the JSON input file (you can change this to any valid path)
            string jsonFilePath = "input.json";

            // Verify that the JSON file exists
            if (!File.Exists(jsonFilePath))
            {
                Console.WriteLine($"JSON file not found at path: {jsonFilePath}");
                return;
            }

            // Read the JSON content
            string jsonContent = File.ReadAllText(jsonFilePath, Encoding.UTF8);

            // -----------------------------------------------------------------
            // Step 1: Configure JsonLayoutOptions for importing JSON data
            // -----------------------------------------------------------------
            JsonLayoutOptions jsonOptions = new JsonLayoutOptions
            {
                // Process JSON arrays as tables so that the result can be saved as CSV easily
                ArrayAsTable = true,

                // Convert numeric and date strings to proper Excel types
                ConvertNumericOrDate = true

                // Optional: ignore titles if you do not want header rows in the CSV
                // IgnoreTitle = true
            };

            // -----------------------------------------------------------------
            // Step 2: Import JSON data into a new workbook
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            try
            {
                // Import the JSON string starting at cell A1 (row 0, column 0)
                JsonUtility.ImportData(jsonContent, sheet.Cells, 0, 0, jsonOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while importing JSON data:");
                Console.WriteLine(ex.Message);
                return;
            }

            // -----------------------------------------------------------------
            // Step 3: Configure CSV save options (default Windows line endings are used)
            // -----------------------------------------------------------------
            TxtSaveOptions csvOptions = new TxtSaveOptions
            {
                // Use comma as the column separator (default)
                Separator = ',',

                // Ensure UTF-8 encoding
                Encoding = Encoding.UTF8

                // Note: TxtSaveOptions does not expose a LineSeparator property in this version.
                // The default line terminator on Windows is CRLF, which satisfies the requirement.
            };

            // -----------------------------------------------------------------
            // Step 4: Save the workbook as CSV using the custom options
            // -----------------------------------------------------------------
            string csvOutputPath = "output.csv";

            try
            {
                // Save using the TxtSaveOptions overload
                workbook.Save(csvOutputPath, csvOptions);
                Console.WriteLine($"CSV file successfully saved to: {csvOutputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving CSV:");
                Console.WriteLine(ex.Message);
                return;
            }

            // -----------------------------------------------------------------
            // Optional: Display a few rows from the generated CSV to verify line endings
            // -----------------------------------------------------------------
            Console.WriteLine("\nFirst few lines of the generated CSV:");
            try
            {
                using (var reader = new StreamReader(csvOutputPath, Encoding.UTF8))
                {
                    for (int i = 0; i < 5; i++)
                    {
                        string line = reader.ReadLine();
                        if (line == null) break;
                        Console.WriteLine(line);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unable to read the generated CSV:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
