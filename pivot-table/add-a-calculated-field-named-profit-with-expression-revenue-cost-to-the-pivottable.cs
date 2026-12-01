// Title: Add a Profit calculated field to an Aspose.Cells PivotTable in C#
// Common Searches: Aspose.Cells C# add calculated field to pivot table profit | Create custom formula [Revenue]-[Cost] in Aspose.Cells pivot | How to use AddCalculatedField with Excel data in .NET | Generate pivot table with calculated Profit column using Aspose.Cells | Refresh and style Aspose.Cells pivot table after adding calculated field
// Tags: Aspose.Cells AddCalculatedField method | C# pivot table calculated field | Aspose.Cells profit calculation in pivot | Excel pivot table custom formula .NET | Aspose.Cells pivot table styling

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotCalculatedFieldDemo
{
    // This C# example demonstrates loading or creating a workbook, building a pivot table from Region, Revenue, and Cost data, adding a calculated field named Profit with the expression [Revenue]-[Cost] via PivotTable.AddCalculatedField, placing the field in the data area, refreshing and calculating the pivot cache, applying a built‑in style, and saving the result.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (if you have an existing file, change the path accordingly)
            const string inputPath = "input.xlsx";
            // Path to the output workbook
            const string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Try to load an existing workbook; if it does not exist, create a new one with sample data
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Create header row
                    cells["A1"].PutValue("Region");
                    cells["B1"].PutValue("Revenue");
                    cells["C1"].PutValue("Cost");

                    // Sample data
                    string[] regions = { "North", "South", "East", "West", "North", "South" };
                    double[] revenues = { 1200, 1500, 1100, 1300, 1400, 1600 };
                    double[] costs = { 800, 900, 700, 850, 950, 1000 };

                    for (int i = 0; i < regions.Length; i++)
                    {
                        int row = i + 2; // Data starts at row 2
                        cells[$"A{row}"].PutValue(regions[i]);
                        cells[$"B{row}"].PutValue(revenues[i]);
                        cells[$"C{row}"].PutValue(costs[i]);
                    }

                    // Save the generated sample workbook so the user can see the source data
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created and saved to \"{inputPath}\".");
                }

                // Work with the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the source range for the pivot table (including headers)
                string sourceRange = "=Sheet1!A1:C" + worksheet.Cells.MaxDataRow + 1;

                // Add a pivot table if it does not already exist
                PivotTable pivotTable;
                if (worksheet.PivotTables.Count == 0)
                {
                    int pivotIndex = worksheet.PivotTables.Add(sourceRange, "E2", "Pivot1");
                    pivotTable = worksheet.PivotTables[pivotIndex];
                    Console.WriteLine("Pivot table created.");
                }
                else
                {
                    pivotTable = worksheet.PivotTables[0];
                    Console.WriteLine("Existing pivot table will be used.");
                }

                // Clear any existing fields to ensure a clean setup
                pivotTable.RowFields.Clear();
                pivotTable.ColumnFields.Clear();
                pivotTable.DataFields.Clear();

                // Add fields to the pivot table
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Region");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Revenue");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Cost");

                // Add a calculated field named "Profit" with the expression [Revenue]-[Cost]
                // The formula must be in the same syntax used by Excel pivot tables.
                pivotTable.AddCalculatedField("Profit", "[Revenue]-[Cost]");
                // Add the calculated field to the data area so it appears in the pivot report
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Profit");

                // Refresh the pivot cache and calculate the data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Optional: Apply a built‑in style for better visual appearance
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Save the workbook with the new pivot table and calculated field
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
