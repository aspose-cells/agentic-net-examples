using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject
using AsposeRange = Aspose.Cells.Range; // Alias to avoid conflict with System.Range

namespace AsposeCellsTableToRangeCopy
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet (source)
                Workbook workbook = new Workbook();
                Worksheet srcSheet = workbook.Worksheets[0];
                srcSheet.Name = "Source";

                // Populate some sample data (5 rows x 4 columns)
                for (int row = 0; row < 5; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        srcSheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Convert the populated area into a table (ListObject)
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = srcSheet.ListObjects.Add(0, 0, 5, 4, true);
                ListObject table = srcSheet.ListObjects[tableIndex];
                table.DisplayName = "SampleTable"; // Set table name

                // Get the Range object that represents the table data (excluding headers)
                AsposeRange tableRange = table.DataRange;

                Console.WriteLine($"Table '{table.DisplayName}' created with address: {tableRange.Address}");

                // Add a new worksheet that will receive the copied range
                Worksheet destSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                destSheet.Name = "Destination";

                // Create a destination range with the same size as the source table range
                // Starting at cell A1 (row 0, column 0) of the destination sheet
                AsposeRange destRange = destSheet.Cells.CreateRange(
                    0,                     // start row
                    0,                     // start column
                    tableRange.RowCount,   // total rows
                    tableRange.ColumnCount // total columns
                );

                // Copy the table range to the destination range using Range.Copy
                tableRange.Copy(destRange);

                Console.WriteLine($"Table range copied to destination worksheet at address: {destRange.Address}");

                // Save the workbook to verify the result
                string outputPath = "TableToRangeCopyDemo.xlsx";
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}