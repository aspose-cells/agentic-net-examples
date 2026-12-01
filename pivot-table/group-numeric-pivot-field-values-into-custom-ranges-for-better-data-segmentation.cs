// Title: C# example: create an Excel pivot table and apply custom numeric grouping to the Amount field using Aspose.Cells
// Common Searches: how to group a numeric pivot field into custom intervals with Aspose.Cells C# | Aspose.Cells PivotField.GroupBy example for amount column | C# create pivot table and set 100‑unit ranges for numeric data in Aspose.Cells | refresh and calculate a pivot table after custom numeric grouping in Aspose.Cells | sample code for custom numeric buckets in an Excel pivot table using Aspose.Cells
// Tags: Aspose.Cells pivot numeric grouping | C# PivotField.GroupBy custom ranges | create pivot table from worksheet data Aspose.Cells | RefreshData CalculateData Aspose.Cells pivot | Excel workbook custom numeric buckets C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotNumericCustomGroupingDemo
{
    // Shows how to build a workbook, populate it with sample data, add a pivot table, and use the PivotField.GroupBy method to group the numeric Amount field into 100‑unit ranges, then refresh, calculate, and save the Excel file with Aspose.Cells for C#.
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
                // 1. Populate sample data
                // ------------------------------------------------------------
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Amount");

                string[] categories = { "Electronics", "Electronics", "Clothing", "Clothing", "Food", "Food", "Electronics", "Clothing", "Food", "Electronics" };
                double[] amounts =    { 120, 250, 45, 80, 30, 190, 410, 75, 210, 560 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].PutValue(categories[i]);   // Column A
                    cells[i + 1, 1].PutValue(amounts[i]);     // Column B
                }

                // ------------------------------------------------------------
                // 2. Create a pivot table based on the data range
                // ------------------------------------------------------------
                string sourceData = "=Sheet1!A1:B11";

                // Destination cell D3 (row 2, column 3 in zero‑based indices)
                int destRow = 2;
                int destColumn = 3;

                // Use the overload that accepts row/column indices (obsolete but available)
                int pivotIndex = sheet.PivotTables.Add(sourceData, destRow, destColumn, "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields: Category to Row area, Amount to Data area
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // ------------------------------------------------------------
                // 3. Define custom numeric ranges for the Amount field
                // ------------------------------------------------------------
                // Base field at index 1 corresponds to "Amount"
                PivotField amountField = pivotTable.BaseFields[1];

                // Group the numeric field into ranges of 100 (0‑99, 100‑199, …, 600+)
                // Using the obsolete overload (still functional)
                bool grouped = amountField.GroupBy(0, double.MaxValue, 100, true);
                if (!grouped)
                {
                    Console.WriteLine("The numeric field could not be grouped with the provided ranges.");
                }
                else
                {
                    Console.WriteLine("Custom numeric grouping applied successfully.");
                }

                // ------------------------------------------------------------
                // 4. Refresh and calculate the pivot table to reflect changes
                // ------------------------------------------------------------
                // RefreshData on PivotTable is obsolete but works; PivotCache.RefreshData is not available in this version
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "PivotNumericCustomGroupingDemo.xlsx";

                // Ensure the directory exists (handle possible null from GetDirectoryName)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
