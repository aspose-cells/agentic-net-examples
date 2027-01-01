using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerPivotFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used for the PivotTable.
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
                int[] years =   { 2020,   2020,   2021,   2021,   2022,   2022 };
                double[] amt =  { 120,    80,    150,    90,    130,    85 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(fruits[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(amt[i]);
                }

                // -----------------------------------------------------------------
                // 3. Create a PivotTable based on the data range.
                // -----------------------------------------------------------------
                string sourceRange = "A1:C7";          // source including headers
                int destRow = 2;   // zero‑based row for cell E3
                int destCol = 4;   // zero‑based column for cell E3

                // Use the non‑obsolete overload
                PivotTableCreateOptions ptOptions = new PivotTableCreateOptions
                {
                    IsXlsClassic = true   // preserve original behavior
                };
                PivotTableCollection pivots = sheet.PivotTables;

                // Depending on the Aspose.Cells version, Add may return an index or a PivotTable.
                // The following works for versions where Add returns a PivotTable.
                PivotTable pivot = pivots.Add(sourceRange, destRow, destCol, ptOptions);

                // Configure fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh data using the recommended API
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 4. Add a Slicer linked to the PivotTable.
                // -----------------------------------------------------------------
                int slicerRow = 0;   // top‑left row (0‑based)
                int slicerCol = 0;   // top‑left column (0‑based)
                string slicerName = "FruitSlicer";

                // Add returns the index of the newly created slicer
                int slicerIndex = sheet.Slicers.Add(pivot, slicerRow, slicerCol, slicerName);
                Slicer slicer = sheet.Slicers[slicerIndex];

                // Explicit connection (optional, Add already links it)
                slicer.AddPivotConnection(pivot);

                // Adjust slicer size using the non‑obsolete Shape properties
                slicer.Shape.WidthPt = 150;
                slicer.Shape.HeightPt = 200;

                // -----------------------------------------------------------------
                // 5. Freeze the rows that contain the slicer so it stays visible.
                // -----------------------------------------------------------------
                // Approximate number of rows occupied by the slicer (1 Excel row ≈ 15 points)
                int approxRowsOccupied = (int)Math.Ceiling(slicer.Shape.HeightPt / 15.0);
                int freezeRow = slicerRow + approxRowsOccupied + 1; // +1 to keep slicer rows visible

                // Freeze panes: freeze 'freezeRow' rows, no columns frozen
                sheet.FreezePanes(freezeRow, 0, freezeRow, 0);

                // -----------------------------------------------------------------
                // 6. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "SlicerPivotFreezeDemo.xlsx";

                // Ensure the directory exists (in case a path is provided)
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Slicer '{slicerName}' linked to PivotTable and rows 1-{freezeRow - 1} are frozen.");
            }
            catch (Exception ex)
            {
                // Runtime safety: report any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}