using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using AsposeRange = Aspose.Cells.Range; // Alias to avoid conflict with System.Range

namespace DisableTableAutoExpand
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook that contains a table.
            // Replace with an actual file path on your machine.
            string sourcePath = "input.xlsx";

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: The file '{sourcePath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(sourcePath);

                // Assume the first worksheet contains the table we want to modify.
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the collection of tables (ListObjects) on the worksheet.
                ListObjectCollection tables = worksheet.ListObjects;

                if (tables.Count == 0)
                {
                    Console.WriteLine("No tables found in the first worksheet.");
                    return;
                }

                // Use the first table for this demonstration.
                ListObject table = tables[0];

                // Retrieve the current data range of the table.
                AsposeRange tableRange = table.DataRange;

                // Calculate the last row index that should remain part of the table.
                int lastRowIndex = tableRange.FirstRow + tableRange.RowCount - 1;

                // Some versions of Aspose.Cells expose the table name via DisplayName.
                string tableName = table.DisplayName ?? "UnnamedTable";

                Console.WriteLine($"Table '{tableName}' original range: {tableRange.RefersTo}");
                Console.WriteLine($"Disabling auto‑expand by fixing the last row at index {lastRowIndex}.");

                // Create options for converting the table to a normal range.
                TableToRangeOptions options = new TableToRangeOptions
                {
                    LastRow = lastRowIndex
                };

                // Convert the table to a regular range using the options.
                table.ConvertToRange(options);

                // Save the modified workbook.
                string outputPath = "output_fixed_range.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Table has been converted to a fixed range and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}