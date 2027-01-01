// Title: How to move a pivot field from the column area to the row area using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# move pivot column field to row field programmatically | change pivot table field placement from column to row in .NET | C# code to reassign Year field from column area to row area in Aspose.Cells pivot table | how to modify pivot table layout by moving fields with Aspose.Cells for .NET | remove a pivot column field and add it as a row field using Aspose.Cells API
// Tags: Aspose.Cells pivot field area change | C# move pivot column field to row | Aspose.Cells modify pivot table layout | programmatic pivot field relocation .NET | Aspose.Cells pivot table field manipulation

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotItemMoveDemo
{
    // The example creates a workbook with sample data, builds a pivot table with the 'Year' field in the column area, then programmatically removes the 'Year' field from the column fields collection, adds it to the row fields, refreshes and recalculates the pivot cache, and finally saves the workbook as PivotItemMoved.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -------------------------------------------------------------
                // 1. Create a new workbook and add sample data for the pivot table
                // -------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Year");
                dataSheet.Cells["C1"].PutValue("Amount");

                // Sample rows
                dataSheet.Cells["A2"].PutValue("Fruit");
                dataSheet.Cells["B2"].PutValue(2020);
                dataSheet.Cells["C2"].PutValue(120);

                dataSheet.Cells["A3"].PutValue("Fruit");
                dataSheet.Cells["B3"].PutValue(2021);
                dataSheet.Cells["C3"].PutValue(150);

                dataSheet.Cells["A4"].PutValue("Vegetable");
                dataSheet.Cells["B4"].PutValue(2020);
                dataSheet.Cells["C4"].PutValue(80);

                dataSheet.Cells["A5"].PutValue("Vegetable");
                dataSheet.Cells["B5"].PutValue(2021);
                dataSheet.Cells["C5"].PutValue(95);

                // -------------------------------------------------------------
                // 2. Add a new worksheet that will host the pivot table
                // -------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

                // Define the source range for the pivot cache
                string sourceRange = "'Data'!A1:C5";

                // Add the pivot table at cell E3 on the pivot sheet
                int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
                PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

                // -------------------------------------------------------------
                // 3. Populate the pivot table: initially put Year in Column area
                // -------------------------------------------------------------
                // Row field: Category
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                // Column field: Year
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                // Data field: Amount (sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh cache and calculate data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                Console.WriteLine("Pivot table created with 'Year' in Column area.");

                // -------------------------------------------------------------
                // 4. Move the pivot field "Year" from Column area to Row area
                // -------------------------------------------------------------
                // Verify that the column field exists
                bool yearInColumn = false;
                foreach (PivotField field in pivotTable.ColumnFields)
                {
                    if (field.Name.Equals("Year", StringComparison.OrdinalIgnoreCase))
                    {
                        yearInColumn = true;
                        break;
                    }
                }

                if (!yearInColumn)
                {
                    Console.WriteLine("Column field 'Year' not found. No move will be performed.");
                }
                else
                {
                    // Remove "Year" from the Column area
                    PivotField yearField = pivotTable.ColumnFields["Year"];
                    pivotTable.ColumnFields.Remove(yearField);

                    // Add "Year" to the Row area (as the last row field)
                    pivotTable.AddFieldToArea(PivotFieldType.Row, "Year");

                    // Refresh cache and recalculate after moving the field
                    pivotTable.RefreshData();
                    pivotTable.CalculateData();

                    Console.WriteLine("Field 'Year' moved from Column area to Row area.");
                }

                // -------------------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------------------
                string outFile = "PivotItemMoved.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
