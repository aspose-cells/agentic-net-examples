using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";
            const string tableName = "Table1";

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file '{inputPath}' not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Get the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            if (worksheet == null)
            {
                Console.WriteLine("Worksheet not found.");
                return;
            }

            // Retrieve the table (ListObject) by name
            ListObject table = worksheet.ListObjects[tableName];
            if (table == null)
            {
                // Fallback: use the first table if the named one is missing
                if (worksheet.ListObjects.Count > 0)
                {
                    table = worksheet.ListObjects[0];
                    Console.WriteLine($"Table '{tableName}' not found. Using first table '{table.DisplayName}'.");
                }
                else
                {
                    Console.WriteLine("No tables found in the worksheet.");
                    return;
                }
            }

            // Set conversion options (LastRow = 0 removes formatting)
            TableToRangeOptions options = new TableToRangeOptions
            {
                LastRow = 0
            };

            // Convert the table to a range
            table.ConvertToRange(options);

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}