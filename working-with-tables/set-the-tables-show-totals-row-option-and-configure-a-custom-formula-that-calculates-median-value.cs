// Title: How to enable the totals row and add a MEDIAN formula to an Excel table using Aspose.Cells for C#
// Common Searches: Aspose.Cells C# enable totals row for ListObject table | Add median calculation to Excel table totals row with Aspose.Cells | Set custom formula in totals row of Aspose.Cells table C# example | Create Excel table with product data and median total using Aspose.Cells | Aspose.Cells ListObject show totals and use MEDIAN function in C#
// Tags: enable totals row Aspose.Cells ListObject | median formula in Excel table totals row | custom totals row formula Aspose.Cells C# | Aspose.Cells table with MEDIAN function | create ListObject table with totals row C#

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableTotals
{
    // The example creates a new workbook, builds a ListObject table with product and amount columns, turns on the totals row, inserts a "Median" label and a MEDIAN([Amount]) formula into the totals row, and saves the file as TableWithMedianTotal.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for the table
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Amount");

                // Data rows
                string[] products = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                double[] amounts = { 120.5, 85.0, 150.75, 60.25, 200.0 };

                for (int i = 0; i < products.Length; i++)
                {
                    cells[i + 1, 0].PutValue(products[i]);   // Column A
                    cells[i + 1, 1].PutValue(amounts[i]);   // Column B
                }

                // Determine the range of the data (including header)
                int firstRow = 0;
                int firstColumn = 0;
                int totalRows = products.Length + 1;   // +1 for header
                int totalColumns = 2;                  // Product & Amount

                // Add a ListObject (Excel Table) to the worksheet
                int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows - 1, totalColumns - 1, true);
                ListObject table = sheet.ListObjects[tableIndex];

                // Enable the Totals Row
                table.ShowTotals = true;

                // Manually set the label and median formula in the totals row
                // Totals row is placed immediately after the data rows
                int totalsRowIndex = totalRows; // zero‑based index
                cells[totalsRowIndex, 0].PutValue("Median");
                cells[totalsRowIndex, 1].Formula = "MEDIAN([Amount])";

                // Save the workbook to a file
                string outputPath = "TableWithMedianTotal.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
