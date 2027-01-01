// Title: Update a Pivot Table Calculated Field Formula to Use a Worksheet Discount Rate Cell with Aspose.Cells in C#
// Common Searches: aspocells c# change calculated field formula to reference a worksheet cell | how to make pivot table calculated field use dynamic discount rate in Aspose.Cells | overwrite existing calculated field in Aspose.Cells pivot table with new formula | refresh pivot cache after updating calculated field formula using Aspose.Cells | example of using cell E1 as discount parameter in Aspose.Cells pivot calculated field
// Tags: Aspose.Cells calculated field formula update | pivot table cell reference in calculated field | C# dynamic discount rate in pivot | refresh pivot cache Aspose.Cells | overwrite calculated field AddCalculatedField

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace UpdateCalculatedFieldDemo
{
    // The example creates a workbook with fruit sales data, builds a pivot table, adds a calculated field 'DiscountedPrice' with a static 10% discount, stores a discount rate in cell E1, then overwrites the calculated field to use the cell reference (1‑Sheet1!$E$1), refreshes the pivot cache, recalculates the pivot, and saves the workbook as UpdatedPivot.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and populate it with sample data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                // Sample data (9 rows)
                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry", "Grape", "Blueberry", "Kiwi", "Cherry", "Grape" };
                int[] years =   { 2020,   2020,       2020,   2020,   2021,   2021,       2021,   2021,   2021 };
                int[] amounts = { 50,    60,         70,     80,     90,     100,        110,    120,    130 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[i + 2, 0].PutValue(fruits[i]);   // Column A
                    cells[i + 2, 1].PutValue(years[i]);   // Column B
                    cells[i + 2, 2].PutValue(amounts[i]); // Column C
                }

                // 2. Create a pivot table based on the data range.
                PivotTableCollection pivots = sheet.PivotTables;

                // Use the non‑obsolete overload that returns a PivotTable directly.
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true   // Preserve classic behavior.
                };
                // A12 corresponds to row index 11 (0‑based) and column index 0.
                PivotTable pivot = pivots.Add("=Sheet1!$A$1:$C$9", 11, 0, options);

                // Add fields to the pivot table.
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // 3. Add an initial calculated field (DiscountedPrice) with a static 10% discount.
                pivot.AddCalculatedField("DiscountedPrice", "='Amount' * 0.9");

                // 4. Define a discount rate parameter in the worksheet (cell E1).
                cells["E1"].PutValue(0.1); // 10% discount rate

                // 5. Update the existing calculated field to use the new parameter.
                // The AddCalculatedField method overwrites a field with the same name.
                pivot.AddCalculatedField("DiscountedPrice", "='Amount' * (1 - Sheet1!$E$1)");
                Console.WriteLine("Calculated field formula updated to use the discount rate in E1.");

                // 6. Refresh and recalculate the pivot table.
                pivot.PivotCache.Refresh();   // Refreshes the underlying cache.
                pivot.CalculateData();

                // 7. Save the workbook.
                string outputPath = "UpdatedPivot.xlsx";

                // Ensure the directory exists before saving.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
