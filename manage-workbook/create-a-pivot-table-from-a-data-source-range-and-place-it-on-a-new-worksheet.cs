// Title: Create a pivot table from a data range on a new worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells create pivot table on separate worksheet from A1:C range | How to define source range for a pivot table with Aspose.Cells in .NET | Set row, column, and data fields for an Aspose.Cells pivot table in C# | Apply a built‑in style to an Aspose.Cells pivot table programmatically | Refresh and calculate pivot table data after creation using Aspose.Cells
// Tags: Aspose.Cells create pivot table from data range | Aspose.Cells add pivot table to new worksheet | Aspose.Cells configure pivot row and column fields | Aspose.Cells set pivot data field aggregation | Aspose.Cells apply built‑in pivot table style | Aspose.Cells refresh and calculate pivot data

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableExample
{
    // The example creates a new workbook, fills a "Data" worksheet with sample sales records, adds a "Pivot" worksheet, defines the source range covering the data, inserts a pivot table at cell A3 named "SalesPivot", assigns the Category field to rows, Year to columns, and sums Sales in the data area, applies a medium built‑in style, refreshes and calculates the pivot, and saves the workbook as PivotTableResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Header row
                dataSheet.Cells["A1"].Value = "Category";
                dataSheet.Cells["B1"].Value = "Year";
                dataSheet.Cells["C1"].Value = "Sales";

                // Sample data rows
                string[] categories = { "Beverages", "Beverages", "Beverages", "Food", "Food", "Food" };
                int[] years = { 2020, 2020, 2021, 2020, 2021, 2021 };
                double[] sales = { 1500, 1800, 2100, 1200, 1300, 1600 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 1; // zero‑based index, row 1 is the second row in the sheet
                    dataSheet.Cells[row, 0].Value = categories[i];
                    dataSheet.Cells[row, 1].Value = years[i];
                    dataSheet.Cells[row, 2].Value = sales[i];
                }

                // -----------------------------------------------------------------
                // 2. Add a new worksheet that will host the pivot table.
                // -----------------------------------------------------------------
                int pivotSheetIndex = workbook.Worksheets.Add();
                Worksheet pivotSheet = workbook.Worksheets[pivotSheetIndex];
                pivotSheet.Name = "Pivot";

                // -----------------------------------------------------------------
                // 3. Define the source range for the pivot table.
                //    The range includes the header row and all data rows.
                // -----------------------------------------------------------------
                // The range string follows Excel A1 notation.
                string sourceRange = $"=Data!A1:C{categories.Length + 1}";

                // -----------------------------------------------------------------
                // 4. Add the pivot table to the pivot worksheet.
                //    The pivot table will be placed starting at cell A3.
                // -----------------------------------------------------------------
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, "A3", "SalesPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // -----------------------------------------------------------------
                // 5. Configure the pivot fields:
                //    - Category  -> Row area
                //    - Year      -> Column area
                //    - Sales     -> Data area (sum)
                // -----------------------------------------------------------------
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: set a built‑in style for better visual appearance.
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // -----------------------------------------------------------------
                // 6. Refresh and calculate the pivot data to ensure it is up‑to‑date.
                // -----------------------------------------------------------------
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 7. Save the workbook to disk.
                // -----------------------------------------------------------------
                string outputPath = "PivotTableResult.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Pivot table created successfully and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
