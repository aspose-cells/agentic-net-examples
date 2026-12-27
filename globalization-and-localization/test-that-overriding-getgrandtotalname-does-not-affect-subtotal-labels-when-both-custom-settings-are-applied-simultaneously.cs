using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGrandTotalSubtotalTest
{
    // Custom globalization settings that override the grand total name retrieval.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        // Override GetGrandTotalName to provide custom names for specific functions.
        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            // Return custom names for Sum and Average functions.
            if (functionType == ConsolidationFunction.Sum)
                return "My Custom Grand Total (Sum)";
            if (functionType == ConsolidationFunction.Average)
                return "My Custom Grand Total (Average)";

            // Fallback to the base implementation for other functions.
            return base.GetGrandTotalName(functionType);
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Sample data
                string[,] data = new string[,]
                {
                    { "Laptop", "North", "1000" },
                    { "Laptop", "South", "1500" },
                    { "Phone",  "North", "800"  },
                    { "Phone",  "South", "1200" },
                    { "Tablet", "North", "500"  },
                    { "Tablet", "South", "700"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[$"A{2 + i}"].PutValue(data[i, 0]);
                    cells[$"B{2 + i}"].PutValue(data[i, 1]);
                    cells[$"C{2 + i}"].PutValue(double.Parse(data[i, 2]));
                }

                // ------------------------------------------------------------
                // 2. Create custom globalization settings and apply them.
                // ------------------------------------------------------------
                CustomGlobalizationSettings customSettings = new CustomGlobalizationSettings();

                // Demonstrate the SetGrandTotalName API (optional but useful).
                customSettings.SetGrandTotalName(ConsolidationFunction.Sum, "Custom Sum Grand Total");
                customSettings.SetGrandTotalName(ConsolidationFunction.Average, "Custom Avg Grand Total");

                // Apply the settings to the workbook.
                workbook.Settings.GlobalizationSettings = customSettings;

                // ------------------------------------------------------------
                // 3. Build a pivot table with both Sum and Average data fields.
                // ------------------------------------------------------------
                // Define the source range (including headers).
                string sourceRange = "A1:C7";

                // Destination cell for the pivot table (E3 -> row 2, column 4, zero‑based).
                int destRow = 2;
                int destColumn = 4;

                // Create options to mimic the classic behavior used by the obsolete overload.
                PivotTableCreateOptions options = new PivotTableCreateOptions { IsXlsClassic = true };

                // Add the pivot table using the overload that returns a PivotTable object.
                PivotTableCollection pivotTables = sheet.PivotTables;
                PivotTable pivot = pivotTables.Add(sourceRange, destRow, destColumn, options);
                pivot.Name = "SalesPivot";

                // Add row field (Product) and column field (Region) for better visibility.
                pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Product column (index 0)
                pivot.AddFieldToArea(PivotFieldType.Column, 1);   // Region column (index 1)

                // Add the first data field (Sales) with Sum function.
                pivot.AddFieldToArea(PivotFieldType.Data, 2); // Sales column (index 2)
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;

                // Add the second data field (Sales) with Average function.
                pivot.AddFieldToArea(PivotFieldType.Data, 2);
                pivot.DataFields[1].Function = ConsolidationFunction.Average;

                // Refresh the pivot cache and calculate the pivot table.
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // 4. Verify that the grand total name is the custom one,
                //    while the subtotal name remains unchanged (property not available).
                // ------------------------------------------------------------
                string grandTotalName = pivot.GrandTotalName;
                string subtotalName = "(property not available in this SDK version)";

                Console.WriteLine("=== Pivot Table Label Verification ===");
                Console.WriteLine($"Grand Total Name (expected custom): {grandTotalName}");
                Console.WriteLine($"Subtotal Name (expected default): {subtotalName}");

                // ------------------------------------------------------------
                // 5. Save the workbook for manual inspection.
                // ------------------------------------------------------------
                string outFile = "GrandTotalSubtotalTest.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during execution:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}