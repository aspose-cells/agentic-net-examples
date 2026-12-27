using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject

namespace AsposeCellsTableSumDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define the path to the Excel file that will contain the table.
            string dataDir = Path.Combine(Directory.GetCurrentDirectory(), "Data");
            Directory.CreateDirectory(dataDir);
            string filePath = Path.Combine(dataDir, "TableData.xlsx");

            // Ensure the sample workbook with a table exists.
            if (!File.Exists(filePath))
            {
                try
                {
                    CreateSampleWorkbookWithTable(filePath);
                    Console.WriteLine($"Sample workbook created at: {filePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            try
            {
                // Load the workbook only if the file exists.
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Workbook not found at: {filePath}");
                    return;
                }

                Workbook workbook = new Workbook(filePath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Choose a cell that belongs to the table (A2 is the first data row).
                Cell sampleCell = worksheet.Cells["A2"];

                // Retrieve the table (ListObject) that the cell belongs to.
                ListObject table = sampleCell.GetTable();
                if (table == null)
                {
                    Console.WriteLine("The specified cell does not belong to any table.");
                    return;
                }

                // Determine the column index of the numeric column (e.g., "Quantity").
                int numericColumnIndex = -1;
                int headerRow = table.StartRow; // Header is the first row of the table.
                for (int col = table.StartColumn; col <= table.EndColumn; col++)
                {
                    string header = worksheet.Cells[headerRow, col].StringValue;
                    if (header.Equals("Quantity", StringComparison.OrdinalIgnoreCase) ||
                        header.Equals("Amount", StringComparison.OrdinalIgnoreCase) ||
                        header.Equals("Value", StringComparison.OrdinalIgnoreCase))
                    {
                        numericColumnIndex = col;
                        break;
                    }
                }

                if (numericColumnIndex == -1)
                {
                    Console.WriteLine("Numeric column not found in the table header.");
                    return;
                }

                // Compute the sum of the numeric column across all data rows.
                double sum = 0.0;
                for (int row = table.StartRow + 1; row <= table.EndRow; row++) // Skip header row.
                {
                    Cell dataCell = worksheet.Cells[row, numericColumnIndex];
                    sum += dataCell.DoubleValue; // Returns 0 for non‑numeric cells.
                }

                Console.WriteLine($"Sum of column \"{worksheet.Cells[headerRow, numericColumnIndex].StringValue}\" is: {sum}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a sample workbook containing a simple table with a numeric column.
        /// </summary>
        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithTable(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate header row.
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Quantity");

                // Populate some sample data rows.
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["A3"].PutValue("Banana");
                ws.Cells["B3"].PutValue(20);
                ws.Cells["A4"].PutValue("Cherry");
                ws.Cells["B4"].PutValue(15);
                ws.Cells["A5"].PutValue("Date");
                ws.Cells["B5"].PutValue(5);

                // Define the range that will become a table (including header).
                int startRow = 0;      // zero‑based index for row 1
                int startColumn = 0;   // column A
                int endRow = 4;        // row 5 (zero‑based)
                int endColumn = 1;     // column B

                // Add the table (ListObject) to the worksheet.
                int tableIndex = ws.ListObjects.Add(startRow, startColumn, endRow, endColumn, true);
                ListObject table = ws.ListObjects[tableIndex];
                table.DisplayName = "SampleTable";

                // Save the workbook.
                wb.Save(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                throw; // Re‑throw to let the caller handle it.
            }
        }
    }
}