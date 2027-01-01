// Title: Add a worksheet, copy source data, and create a linked PivotTable with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy a range to a new worksheet and generate a linked pivot table | Create a pivot table that references another sheet using Aspose.Cells .NET | C# example for adding a worksheet, duplicating data, and building a linked PivotTable | How to refresh the pivot cache after creating a linked PivotTable in Aspose.Cells | Aspose.Cells code to apply a built‑in style to a linked pivot table
// Tags: add worksheet and copy range Aspose.Cells | linked pivot table source sheet Aspose.Cells | pivot table creation with PivotTableCreateOptions C# | refresh pivot cache Aspose.Cells | apply built‑in pivot table style Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotExample
{
    // The sample creates a Workbook, populates the first sheet with fruit data, adds a second worksheet named "CopyData", copies the source range A1:C9 to the new sheet, and then creates a linked PivotTable that references the copied range. The PivotTable is placed at cell E5, configured with row, column, and data fields, styled with a built‑in medium theme, refreshed, calculated, and the workbook is saved as "LinkedPivotTableDemo.xlsx".
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add sample source data to the first sheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceData";

                // Populate sample data (Fruit, Year, Amount)
                string[,] data = new string[,]
                {
                    { "fruit", "year", "amount" },
                    { "grape", "2020", "50" },
                    { "blueberry", "2020", "60" },
                    { "kiwi", "2020", "70" },
                    { "cherry", "2020", "80" },
                    { "grape", "2021", "90" },
                    { "blueberry", "2021", "100" },
                    { "kiwi", "2021", "110" },
                    { "cherry", "2021", "120" }
                };

                for (int r = 0; r < data.GetLength(0); r++)
                {
                    for (int c = 0; c < data.GetLength(1); c++)
                    {
                        sourceSheet.Cells[r, c].Value = data[r, c];
                    }
                }

                // -----------------------------------------------------------------
                // 2. Add a new worksheet and copy the source data into it.
                // -----------------------------------------------------------------
                Worksheet copySheet = workbook.Worksheets.Add("CopyData");

                // Copy the range A1:C9 from sourceSheet to copySheet (A1:C9)
                int rows = 9;   // total rows to copy
                int cols = 3;   // total columns to copy
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        copySheet.Cells[r, c].Value = sourceSheet.Cells[r, c].Value;
                    }
                }

                // -----------------------------------------------------------------
                // 3. Create a linked PivotTable on the new worksheet that references the copied data.
                // -----------------------------------------------------------------
                string pivotSource = "=CopyData!A1:C9";

                // Destination cell where the PivotTable will be placed (E5)
                int destRow = 4;    // zero‑based index for row 5
                int destColumn = 4; // zero‑based index for column E

                PivotTableCollection pivots = copySheet.PivotTables;
                var options = new PivotTableCreateOptions(); // default options
                PivotTable pivot = pivots.Add(pivotSource, destRow, destColumn, options);

                // Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, "fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "year");
                pivot.AddFieldToArea(PivotFieldType.Data, "amount");

                // Apply a built‑in style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Refresh the cache and calculate the PivotTable data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 4. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "LinkedPivotTableDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
