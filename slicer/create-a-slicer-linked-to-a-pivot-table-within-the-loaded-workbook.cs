using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Slicers;

namespace SlicerDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks.
            string sourcePath = "InputWorkbook.xlsx";
            string outputPath = "WorkbookWithSlicer.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data.
                if (File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet dataSheet = workbook.Worksheets[0];
                    dataSheet.Name = "Data";

                    // Header row.
                    dataSheet.Cells["A1"].PutValue("Fruit");
                    dataSheet.Cells["B1"].PutValue("Year");
                    dataSheet.Cells["C1"].PutValue("Amount");

                    // Sample data.
                    string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Cherry", "Apple", "Cherry", "Banana", "Cherry" };
                    int[] years =   { 2020,   2020,   2021,   2021,   2020,   2022,   2022,   2022,   2021 };
                    int[] amounts = { 50,    70,    30,    90,    40,    60,    80,    55,    65 };

                    for (int i = 0; i < fruits.Length; i++)
                    {
                        dataSheet.Cells[i + 1, 0].PutValue(fruits[i]);   // Column A
                        dataSheet.Cells[i + 1, 1].PutValue(years[i]);   // Column B
                        dataSheet.Cells[i + 1, 2].PutValue(amounts[i]); // Column C
                    }

                    Console.WriteLine("Created a new workbook with sample data.");
                }

                // ------------------------------------------------------------
                // 1. Create a PivotTable that will be the source of the slicer.
                // ------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                pivotSheet.Name = "Pivot";

                // Source range for the pivot table (including header row).
                string sourceRange = "=Data!A1:C9";

                // Add the pivot table.
                PivotTableCollection pivots = pivotSheet.PivotTables;
                int pivotIndex = pivots.Add(sourceRange, "A3", "FruitPivot");
                PivotTable pivotTable = pivots[pivotIndex];

                // Configure fields.
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a style.
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh data.
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                Console.WriteLine("Pivot table created and populated.");

                // ------------------------------------------------------------
                // 2. Add a slicer linked to the pivot table.
                // ------------------------------------------------------------
                // Place the slicer at cell E3 (column index 4, row index 2, zero‑based).
                int slicerIndex = pivotSheet.Slicers.Add(pivotTable, 4, 2, "FruitSlicer");
                Slicer slicer = pivotSheet.Slicers[slicerIndex];

                // Link the slicer to the pivot table.
                slicer.AddPivotConnection(pivotTable);

                // Optional: set a visual style for the slicer if supported.
                // slicer.SlicerStyle = SlicerStyleType.SlicerStyleLight1; // Uncomment if property exists in your version.

                Console.WriteLine("Slicer added and linked to the pivot table.");

                // ------------------------------------------------------------
                // 3. Save the workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}