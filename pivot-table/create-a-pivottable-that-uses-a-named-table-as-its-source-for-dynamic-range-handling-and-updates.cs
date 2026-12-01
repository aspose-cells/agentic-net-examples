// Title: Generate a dynamic PivotTable from a named ListObject table in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells create pivot table from ListObject named table C# | how to refresh a pivot table after resizing an Excel table with Aspose.Cells | set pivot source to an Excel table name using Aspose.Cells .NET | add rows to a ListObject and update the pivot automatically in C# | apply PivotTableStyleMedium10 to a pivot table with Aspose.Cells
// Tags: create pivot table from listobject Aspose.Cells | dynamic pivot source named table C# | resize listobject and refresh pivot Aspose.Cells | apply pivot table style medium10 Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Tables;

namespace PivotTableFromNamedTable
{
    // The example builds a new workbook, fills it with sample sales data, converts the range into a named ListObject called "SalesData", and creates a PivotTable named "SalesPivot" that uses this table as its source. It adds row, column, and data fields, applies a medium‑10 style, and refreshes the pivot. After appending additional rows, the ListObject is resized, the pivot is refreshed again, and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data (Header + 10 rows)
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] categories = { "Fruit", "Vegetable", "Beverage", "Snack", "Dairy" };
                Random rnd = new Random();
                for (int row = 2; row <= 11; row++)
                {
                    cells[$"A{row}"].PutValue(categories[rnd.Next(categories.Length)]);
                    cells[$"B{row}"].PutValue(2020 + rnd.Next(3)); // 2020‑2022
                    cells[$"C{row}"].PutValue(rnd.Next(10, 100));
                }

                // 3. Convert the range into a named table (ListObject)
                ListObjectCollection tables = sheet.ListObjects;
                int tableIndex = tables.Add(0, 0, 10, 2, true); // rows 0‑10, cols 0‑2
                ListObject table = tables[tableIndex];
                table.DisplayName = "SalesData"; // Excel table name (used as source for pivot)
                table.TableStyleType = TableStyleType.TableStyleMedium9;
                table.ShowTotals = true;
                table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum; // Amount column

                // 4. Create a PivotTable that uses the named table as its source
                // Destination cell for the pivot table (E3 -> row 2, column 4, zero‑based)
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIdx = pivots.Add(table.DisplayName, 2, 4, "SalesPivot");
                PivotTable pivot = pivots[pivotIdx];

                // 5. Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Optional: Apply a style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // 6. Refresh and calculate the pivot table
                pivot.RefreshData();
                pivot.CalculateData();

                // 7. Demonstrate dynamic range handling: append new rows
                for (int row = 12; row <= 15; row++)
                {
                    cells[$"A{row}"].PutValue("Fruit");
                    cells[$"B{row}"].PutValue(2023);
                    cells[$"C{row}"].PutValue(rnd.Next(20, 120));
                }

                // Resize the table to include the new rows
                table.Resize(table.StartRow, table.StartColumn, 15, table.EndColumn, true);

                // Refresh the pivot table again to pick up the new data
                pivot.RefreshData();
                pivot.CalculateData();

                // 8. Save the workbook
                string outFile = "PivotTableFromNamedTable.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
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
