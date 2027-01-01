using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableTotalsDemo
{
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

                // Populate sample data (A1:C5)
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Item");
                cells["C1"].PutValue("Amount");

                // Data rows
                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(120);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(80);

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(50);

                cells["A5"].PutValue("Fruit");
                cells["B5"].PutValue("Apple");
                cells["C5"].PutValue(130);

                // Define the range that will become a table (ListObject)
                // The range includes the header row and all data rows
                int firstRow = 0;      // zero‑based index for row 1
                int firstColumn = 0;   // zero‑based index for column A
                int totalRows = 5;     // rows 1‑5 (including header)
                int totalColumns = 3;  // columns A‑C

                // Add a table (ListObject) to the worksheet.
                // The last parameter indicates that the range has a header row.
                int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                ListObject table = sheet.ListObjects[tableIndex];

                // Enable the totals row for the table
                table.ShowTotals = true;

                // Configure a custom totals formula for the "Item" column that counts distinct values
                ListColumn itemColumn = table.ListColumns["Item"];
                if (itemColumn == null)
                {
                    throw new InvalidOperationException("Column 'Item' was not found in the table.");
                }

                // Set the totals calculation to Custom and provide the distinct‑count formula.
                // Use dynamic to avoid compile‑time dependency on the TotalFormula property (available in newer versions).
                itemColumn.TotalsCalculation = TotalsCalculation.Custom;
                ((dynamic)itemColumn).TotalFormula = "SUM(1/COUNTIF([Item],[Item]))";

                // Optionally, set a label for the totals row in another column
                ListColumn categoryColumn = table.ListColumns["Category"];
                if (categoryColumn != null)
                {
                    categoryColumn.TotalsCalculation = TotalsCalculation.None;
                    ((dynamic)categoryColumn).TotalFormula = "\"Distinct Items\"";
                }

                // Recalculate the workbook to ensure the formula result is up‑to‑date
                workbook.CalculateFormula();

                // Save the workbook
                string outputPath = "TableWithDistinctCountTotals.xlsx";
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