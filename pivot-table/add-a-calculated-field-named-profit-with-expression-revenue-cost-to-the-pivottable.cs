// Title: How to add a Profit calculated field (Revenue minus Cost) to an Excel PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add calculated field to pivot table profit | Create profit column in Excel pivot using Aspose.Cells .NET | C# example for adding [Revenue]-[Cost] calculated field in Aspose.Cells pivot | How to use PivotTable.AddCalculatedField in Aspose.Cells for .NET | Set number format for calculated field in Aspose.Cells pivot table C#
// Tags: Aspose.Cells pivot calculated field | C# add profit field to Excel pivot | PivotTable.AddCalculatedField method | Excel pivot number format .NET | Generate PivotWithCalculatedField.xlsx with Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AddCalculatedFieldDemo
{
    // The sample creates a workbook, fills it with Region, Revenue, and Cost data, defines a source range, adds a pivot table, places Region as a row field, adds Revenue as a data field, creates a calculated field named Profit using the expression [Revenue]-[Cost], adds the Profit field to the data area, applies a two‑decimal number format, refreshes the pivot cache, calculates the data, and saves the file as PivotWithCalculatedField.xlsx.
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

                // Populate sample data with Revenue and Cost columns
                // Header row
                cells[0, 0].PutValue("Region");
                cells[0, 1].PutValue("Revenue");
                cells[0, 2].PutValue("Cost");

                // Data rows
                string[] regions = { "North", "South", "East", "West", "North", "South" };
                double[] revenues = { 1200, 1500, 1100, 1300, 1400, 1600 };
                double[] costs =    { 800,  900,  700,  850,  950,  1050 };

                for (int i = 0; i < regions.Length; i++)
                {
                    int row = i + 1;
                    cells[row, 0].PutValue(regions[i]);
                    cells[row, 1].PutValue(revenues[i]);
                    cells[row, 2].PutValue(costs[i]);
                }

                // Define the source range for the pivot table (including header)
                string sourceRange = $"=Sheet1!A1:C{regions.Length + 1}";

                // Add a pivot table to the worksheet using a non‑obsolete overload
                PivotTableCollection pivotTables = sheet.PivotTables;
                var options = new PivotTableCreateOptions { IsXlsClassic = true };
                // Add returns a PivotTable object in recent API versions
                PivotTable pivot = pivotTables.Add(sourceRange, 4, 4, options);

                // Add a row field (Region)
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");

                // Add the original data field (Revenue) to the data area
                pivot.AddFieldToArea(PivotFieldType.Data, "Revenue");

                // Add a calculated field named "Profit" with the expression [Revenue]-[Cost]
                pivot.AddCalculatedField("Profit", "[Revenue]-[Cost]");

                // Add the calculated field to the data area so it appears in the pivot table
                pivot.AddFieldToArea(PivotFieldType.Data, "Profit");

                // Optional: set a number format for the Profit field
                PivotField profitField = pivot.DataFields[pivot.DataFields.Count - 1];
                profitField.Number = 2; // Two decimal places

                // Refresh the pivot cache and calculate the pivot table data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook to a file
                string outputPath = "PivotWithCalculatedField.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
