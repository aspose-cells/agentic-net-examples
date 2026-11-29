// Title: Generate a Pivot Table on a New Worksheet from Existing Data Using Aspose.Cells for .NET (C#)
// Common Searches: how to create a pivot table on a separate sheet with Aspose.Cells C# | Aspose.Cells C# add pivot table from existing worksheet range | C# code sample for building a pivot table and applying a built‑in style with Aspose.Cells | determine used data range for pivot source in an Aspose.Cells workbook | save workbook containing a pivot table using Aspose.Cells .NET
// Tags: Aspose.Cells create pivot table C# | add pivot table to new worksheet Aspose.Cells | define pivot source range Aspose.Cells | apply built‑in pivot style Aspose.Cells | refresh and calculate pivot data Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableExample
{
    // The example loads or creates a workbook with sample data, adds a new worksheet named "PivotReport", computes the used data range, inserts a pivot table at cell E5, assigns Category to rows, Year to columns, and Sales (sum) to the data area, applies a medium built‑in style, refreshes and calculates the pivot, and finally saves the workbook as WorkbookWithPivot.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to a source workbook (if it exists). If not, we will create one with sample data.
                const string sourcePath = "SourceData.xlsx";

                Workbook workbook;

                if (System.IO.File.Exists(sourcePath))
                {
                    // Load existing workbook
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    // Create a new workbook and populate it with sample data
                    workbook = new Workbook();
                    Worksheet dataSheet = workbook.Worksheets[0];
                    dataSheet.Name = "Data";

                    Cells cells = dataSheet.Cells;

                    // Header row
                    cells["A1"].Value = "Category";
                    cells["B1"].Value = "Year";
                    cells["C1"].Value = "Sales";

                    // Sample rows
                    string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
                    int[] years = { 2020, 2021, 2020, 2021, 2020, 2021 };
                    double[] sales = { 1200, 1500, 800, 950, 1300, 870 };

                    for (int i = 0; i < categories.Length; i++)
                    {
                        cells[i + 1, 0].Value = categories[i];
                        cells[i + 1, 1].Value = years[i];
                        cells[i + 1, 2].Value = sales[i];
                    }

                    // Save the generated source file (optional, helps debugging)
                    workbook.Save(sourcePath);
                }

                // Ensure the first worksheet contains the source data
                Worksheet sourceWorksheet = workbook.Worksheets[0];

                // Add a new worksheet that will host the pivot table
                int pivotSheetIdx = workbook.Worksheets.Add();
                Worksheet pivotWorksheet = workbook.Worksheets[pivotSheetIdx];
                pivotWorksheet.Name = "PivotReport";

                // Determine the used range of the source data (including header)
                int lastDataRow = sourceWorksheet.Cells.MaxDataRow + 1; // Excel rows are 1‑based
                string sourceRange = $"={sourceWorksheet.Name}!A1:C{lastDataRow}";

                // Add a pivot table to the new sheet at cell E5
                PivotTableCollection pivotTables = pivotWorksheet.PivotTables;
                int pivotIdx = pivotTables.Add(sourceRange, "E5", "SalesPivot");
                PivotTable pivot = pivotTables[pivotIdx];

                // Configure the pivot fields
                // Row area: Category
                // Column area: Year
                // Data area: Sales (default aggregation is Sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Apply a built‑in style for better visual appearance
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh the cache and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the workbook containing the pivot table
                const string outputPath = "WorkbookWithPivot.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Pivot table created successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
