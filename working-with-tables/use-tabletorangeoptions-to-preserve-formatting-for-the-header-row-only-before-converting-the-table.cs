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

            // Ensure the input file exists; create a simple workbook with a table if it does not.
            if (!File.Exists(inputPath))
            {
                var wbTemplate = new Workbook();
                var wsTemplate = wbTemplate.Worksheets[0];

                // Sample data
                wsTemplate.Cells["A1"].PutValue("Header1");
                wsTemplate.Cells["B1"].PutValue("Header2");
                wsTemplate.Cells["A2"].PutValue("Data1");
                wsTemplate.Cells["B2"].PutValue("Data2");

                // Add a table covering the data range (including header)
                int firstRow = 0;          // zero‑based index
                int firstColumn = 0;
                int totalRows = 2;         // header + one data row
                int totalColumns = 2;
                int tableIndex = wsTemplate.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                wsTemplate.ListObjects[tableIndex].DisplayName = "SampleTable";

                wbTemplate.Save(inputPath);
            }

            // Load the workbook (ensure the file exists before loading)
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Input file not found: {inputPath}");

            var workbook = new Workbook(inputPath);
            var worksheet = workbook.Worksheets[0];

            // Ensure there is at least one table
            if (worksheet.ListObjects.Count == 0)
                throw new InvalidOperationException("No tables (ListObjects) found in the worksheet.");

            var table = worksheet.ListObjects[0];

            // Convert the table to a normal range (preserves existing formatting by default)
            table.ConvertToRange();

            // Save the modified workbook
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}