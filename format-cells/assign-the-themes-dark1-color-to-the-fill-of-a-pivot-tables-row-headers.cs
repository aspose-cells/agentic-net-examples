using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Drawing;

namespace PivotTableRowHeaderThemeFill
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
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] categories = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
                int[] years = { 2020, 2020, 2021, 2021, 2022, 2022 };
                double[] amounts = { 50, 60, 70, 80, 90, 100 };

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(categories[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(amounts[i]);
                }

                // ------------------------------------------------------------
                // 2. Add a pivot table based on the data range
                // ------------------------------------------------------------
                string sourceData = "=Sheet1!A1:C7";

                // Destination cell (E3) -> zero‑based row 2, column 4
                int pivotIndex = sheet.PivotTables.Add(sourceData, 2, 4, "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh and calculate the pivot table
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Retrieve the theme's Background1 color (used as Dark1 equivalent)
                // ------------------------------------------------------------
                Color background1 = workbook.GetThemeColor(ThemeColorType.Background1);

                // ------------------------------------------------------------
                // 4. Create a style that uses the Background1 color as a solid fill
                // ------------------------------------------------------------
                Style rowHeaderStyle = workbook.CreateStyle();
                rowHeaderStyle.ForegroundColor = background1;
                rowHeaderStyle.Pattern = BackgroundType.Solid;

                // ------------------------------------------------------------
                // 5. Apply the style to the pivot table's row header cells
                // ------------------------------------------------------------
                // TableRange2 returns the whole pivot table area.
                CellArea tableArea = pivot.TableRange2;
                int headerColumn = tableArea.StartColumn;

                for (int r = tableArea.StartRow; r <= tableArea.EndRow; r++)
                {
                    Cell cell = cells[r, headerColumn];
                    cell.SetStyle(rowHeaderStyle);
                }

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PivotRowHeaderDark1Fill.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}