using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Drawing;   // For ThemeColorType

namespace ApplyAccent2ToPivotSummary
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

                // ------------------------------------------------------------
                // 1. Populate sample data for the pivot table
                // ------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Sample data rows
                string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
                string[] regions = { "North", "South", "North", "South", "East", "West" };
                double[] sales = { 1200, 850, 430, 670, 1500, 300 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(regions[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // ------------------------------------------------------------
                // 2. Create a pivot table based on the data range
                // ------------------------------------------------------------
                // Define the source data range (A1:C7)
                string sourceRange = "=Sheet1!A1:C7";

                // Destination top‑left cell for the pivot table ("E3")
                int destRow = 2;    // zero‑based index for row 3
                int destColumn = 4; // zero‑based index for column E

                // Use the newer overload to avoid deprecation warnings
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the obsolete method
                    IsXlsClassic = true
                };

                // Add the pivot table and obtain the PivotTable object directly
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, destRow, destColumn, options);

                // Add fields: Category (row), Region (column), Sales (data)
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Optional: give the data field a friendly display name
                pivot.DataFields[0].DisplayName = "Total Sales";

                // Refresh the pivot cache and calculate the pivot data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Apply the theme's Accent2 color to the summary (data) cells
                // ------------------------------------------------------------
                // The summary cells are the data body range of the pivot table
                CellArea dataArea = pivot.DataBodyRange;

                // Retrieve the Accent2 color from the workbook's theme
                Color accent2 = workbook.GetThemeColor(ThemeColorType.Accent2);

                // Create a style that uses Accent2 as fill
                Style accentStyle = workbook.CreateStyle();
                accentStyle.ForegroundColor = accent2;
                accentStyle.Pattern = BackgroundType.Solid;

                // Apply the style to each cell in the data area
                for (int row = dataArea.StartRow; row <= dataArea.EndRow; row++)
                {
                    for (int col = dataArea.StartColumn; col <= dataArea.EndColumn; col++)
                    {
                        Cell cell = cells[row, col];
                        // Merge with existing style to keep other formatting
                        Style existing = cell.GetStyle();
                        existing.ForegroundColor = accentStyle.ForegroundColor;
                        existing.Pattern = accentStyle.Pattern;
                        cell.SetStyle(existing);
                    }
                }

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PivotTable_With_Accent2_Fill.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}