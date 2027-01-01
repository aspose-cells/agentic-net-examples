// Title: How to reorder row PivotFields to change hierarchy order in an Aspose.Cells pivot table using C#
// Common Searches: Aspose.Cells C# reorder pivot table row fields programmatically | change row field order in Excel pivot table with Aspose.Cells API | move PivotField position in row area using Aspose.Cells for .NET | set pivot table row hierarchy to Year then Fruit with Aspose.Cells | clear and re‑add row fields to modify pivot hierarchy Aspose.Cells C#
// Tags: pivot row field reordering Aspose.Cells | change pivot hierarchy order C# | clear row fields and add Aspose.Cells | row area field sequence Excel pivot | Aspose.Cells pivot table field arrangement

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotFieldReorderDemo
{
    // The sample creates a workbook, fills it with fruit, year, and amount data, adds a pivot table with 'Fruit' and 'Year' as row fields, then clears the row fields and re‑adds them in the order 'Year' then 'Fruit' to alter the hierarchy, refreshes the cache, calculates the data, and saves the file as ReorderedPivotTable.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "ReorderedPivotTable.xlsx";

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
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Data rows
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry", "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years =   { 2020,   2020,      2020,   2020,   2021,   2021,      2021,   2021 };
                int[] amounts = { 50,    60,        70,     80,     90,     100,       110,    120 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 2, 1].PutValue(years[i]);   // Column B
                    cells[i + 2, 2].PutValue(amounts[i]); // Column C
                }

                // ------------------------------------------------------------
                // 2. Create a pivot table based on the data range
                // ------------------------------------------------------------
                // Define the source data range (including headers)
                string sourceRange = "=Sheet1!A1:C9";

                // Use the non‑obsolete overload to add a pivot table at cell E3 (row 2, column 4)
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the old overload
                    IsXlsClassic = true
                };
                PivotTable pivot = sheet.PivotTables.Add(sourceRange, 2, 4, options);

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Row, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a style (optional)
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Refresh the cache and calculate data
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 3. Reorder the row fields to change the hierarchy display order
                // ------------------------------------------------------------
                // Clear existing row fields and add them in the desired order: Year first, then Fruit
                pivot.RowFields.Clear();
                pivot.AddFieldToArea(PivotFieldType.Row, "Year");
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");

                // Refresh again to apply the new order
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The pivot table now shows the row hierarchy as: Year -> Fruit.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
