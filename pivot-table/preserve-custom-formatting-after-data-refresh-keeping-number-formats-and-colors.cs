// Title: Retaining custom number formats and cell colors when refreshing a PivotTable with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells preserve cell formatting after pivot table refresh C# | keep custom number format in pivot table when updating source data using Aspose | refresh PivotTable without losing background color Aspose.Cells .NET | C# example of PreserveCellFormattingOnUpdate flag for pivot tables | add new rows and recalculate pivot while retaining styles with Aspose.Cells
// Tags: pivot table style preservation Aspose.Cells | retain custom number format after pivot refresh | Aspose.Cells keep cell colors on pivot update | C# refresh pivot cache without losing formatting | apply custom currency style to pivot data cell

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using System.Drawing;

namespace PreserveFormattingAfterRefresh
{
    // The sample creates a workbook with a PivotTable, applies a custom currency style, dark‑green font, and light‑yellow background to a data cell, enables the PreserveCellFormattingOnUpdate flag, adds a new source row, refreshes the pivot cache, recalculates the table, verifies that the formatting remains, and saves the refreshed file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the sample workbook
            string inputPath = "SamplePivot.xlsx";
            string outputPath = "SamplePivot_Refreshed.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Ensure a sample workbook exists (create if missing)
                // ------------------------------------------------------------
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");

                    // Create a new workbook and get the first worksheet
                    Workbook wbCreate = new Workbook();
                    Worksheet wsCreate = wbCreate.Worksheets[0];
                    Cells cells = wsCreate.Cells;

                    // Populate sample data (A1:C6)
                    // Header
                    cells["A1"].PutValue("Category");
                    cells["B1"].PutValue("Date");
                    cells["C1"].PutValue("Amount");

                    // Data rows
                    string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Grain" };
                    DateTime[] dates = {
                        new DateTime(2023, 1, 10),
                        new DateTime(2023, 2, 15),
                        new DateTime(2023, 1, 20),
                        new DateTime(2023, 3, 5),
                        new DateTime(2023, 2, 28)
                    };
                    double[] amounts = { 120.5, 85.75, 60.0, 45.25, 30.0 };

                    for (int i = 0; i < categories.Length; i++)
                    {
                        int row = i + 1;
                        cells[row, 0].PutValue(categories[i]);
                        cells[row, 1].PutValue(dates[i]);
                        cells[row, 2].PutValue(amounts[i]);
                    }

                    // Create a PivotTable based on the data range A1:C6
                    PivotTableCollection pivots = wsCreate.PivotTables;
                    var options = new PivotTableCreateOptions { IsXlsClassic = true };
                    // "E3" corresponds to row index 2, column index 4 (zero‑based)
                    PivotTable pivot = pivots.Add("=Sheet1!A1:C6", 2, 4, options);

                    // Configure the PivotTable fields
                    pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                    pivot.AddFieldToArea(PivotFieldType.Column, "Date");
                    pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                    // ------------------------------------------------------------
                    // Step 2: Apply custom formatting to a sample data cell in the PivotTable
                    // ------------------------------------------------------------
                    // Create a style for the data field (currency with two decimals)
                    Style dataStyle = wbCreate.CreateStyle();
                    dataStyle.Custom = "$#,##0.00";               // Custom number format
                    dataStyle.Font.Color = Color.DarkGreen;       // Font color
                    dataStyle.ForegroundColor = Color.LightYellow;
                    dataStyle.Pattern = BackgroundType.Solid;

                    // Apply the style to the first data cell (E5) of the PivotTable
                    Cell pivotDataCell = wsCreate.Cells["E5"];
                    pivotDataCell.SetStyle(dataStyle);

                    // Preserve formatting on refresh
                    pivot.PreserveCellFormattingOnUpdate = true;

                    // Save the workbook
                    wbCreate.Save(inputPath);
                    Console.WriteLine($"Sample workbook created at \"{inputPath}\".");
                }

                // ------------------------------------------------------------
                // Step 3: Load the workbook and modify source data
                // ------------------------------------------------------------
                Console.WriteLine($"Loading workbook \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells srcCells = worksheet.Cells;

                // Add a new data row to simulate a data change
                int newRowIdx = srcCells.MaxDataRow + 1;
                srcCells[newRowIdx, 0].PutValue("Fruit");
                srcCells[newRowIdx, 1].PutValue(new DateTime(2023, 4, 12));
                srcCells[newRowIdx, 2].PutValue(95.3);
                Console.WriteLine("Added a new data row to the source table.");

                // ------------------------------------------------------------
                // Step 4: Refresh the PivotTable while preserving formatting
                // ------------------------------------------------------------
                PivotTableCollection pivotTables = worksheet.PivotTables;
                if (pivotTables.Count == 0)
                {
                    Console.WriteLine("No PivotTable found in the worksheet. Exiting.");
                    return;
                }

                PivotTable pivotTable = pivotTables[0];

                // Ensure the PreserveCellFormattingOnUpdate flag is set (redundant if already set)
                pivotTable.PreserveCellFormattingOnUpdate = true;

                // Refresh data via the underlying cache and recalculate the PivotTable
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();
                Console.WriteLine("PivotTable refreshed.");

                // ------------------------------------------------------------
                // Step 5: Verify that custom formatting is still applied
                // ------------------------------------------------------------
                Cell pivotDataCellAfter = worksheet.Cells["E5"];
                Style afterRefreshStyle = pivotDataCellAfter.GetStyle();

                Console.WriteLine("After refresh, sample data cell formatting:");
                Console.WriteLine($"  Custom Number Format: \"{afterRefreshStyle.Custom}\"");
                Console.WriteLine($"  Font Color: {afterRefreshStyle.Font.Color}");
                Console.WriteLine($"  Background Color: {afterRefreshStyle.ForegroundColor}");

                // ------------------------------------------------------------
                // Step 6: Save the refreshed workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Refreshed workbook saved as \"{outputPath}\".");

                // ------------------------------------------------------------
                // Completion message
                // ------------------------------------------------------------
                Console.WriteLine("Process completed successfully.");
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
