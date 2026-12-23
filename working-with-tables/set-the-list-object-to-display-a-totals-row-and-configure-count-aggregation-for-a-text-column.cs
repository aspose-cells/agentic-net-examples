using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data
            // Header row
            cells["A1"].PutValue("Category");   // Text column
            cells["B1"].PutValue("Amount");     // Numeric column

            // Data rows
            string[] categories = { "A", "B", "A", "B", "C" };
            double[] amounts = { 10, 20, 30, 40, 50 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 1, 0].PutValue(categories[i]); // Column A (text)
                cells[i + 1, 1].PutValue(amounts[i]);   // Column B (numeric)
            }

            // Define the range that will become a ListObject (table)
            int firstRow = 0;          // zero‑based index for row 1
            int firstColumn = 0;       // zero‑based index for column A
            int totalRows = categories.Length + 1; // +1 for header
            int totalColumns = 2;      // A and B

            // Add the ListObject to the worksheet
            int tableIndex = worksheet.ListObjects.Add(firstRow, firstColumn,
                                                       firstRow + totalRows - 1,
                                                       firstColumn + totalColumns - 1,
                                                       true);
            ListObject table = worksheet.ListObjects[tableIndex];

            // Enable the totals row
            table.ShowTotals = true;

            // Configure Count aggregation for the text column (Category column, index 0)
            table.ListColumns[0].TotalsCalculation = TotalsCalculation.Count;

            // Optional: set a label for the totals row in the same column
            table.ListColumns[0].TotalsRowLabel = "Count";

            // Save the workbook
            string outputPath = "ListObjectTotalsCount.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}