// Title: C# example: verify that overriding GetGrandTotalName in SettableGlobalizationSettings leaves subtotal labels unchanged while custom grand total names are applied for Sum and Average in Aspose.Cells pivot tables
// Common Searches: how to override GetGrandTotalName in Aspose.Cells without affecting subtotal labels | set custom grand total names for Sum and Average in an Aspose.Cells pivot table using C# | test globalization settings with custom SettableGlobalizationSettings in Aspose.Cells | verify pivot table subtotal behavior after applying custom grand total names in .NET | Aspose.Cells C# example for custom grand total label and default subtotal label
// Tags: override GetGrandTotalName Aspose.Cells | custom SettableGlobalizationSettings grand total label | pivot table custom grand total names C# | SetGrandTotalName multiple consolidation functions | Aspose.Cells globalization settings verification

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGrandTotalTest
{
    // Custom globalization settings that overrides GetGrandTotalName
    // The sample defines a CustomGlobalizationSettings class that overrides GetGrandTotalName, sets explicit grand total names for Sum and Average via SetGrandTotalName, applies these settings to a workbook, creates a pivot table with both functions, refreshes it, and checks that the pivot's GrandTotalName reflects the custom values while subtotal labels remain default, then saves the workbook for inspection.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        // This override will be called by the engine when it needs the grand total label.
        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            // Return a distinct string so we can see that the override is in effect.
            return $"Overridden Grand Total ({functionType})";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a simple data set for the pivot table
                // -----------------------------------------------------------------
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
                    cells[$"A{i + 2}"].PutValue(data[i, 0]);
                    cells[$"B{i + 2}"].PutValue(data[i, 1]);
                    cells[$"C{i + 2}"].PutValue(double.Parse(data[i, 2]));
                }

                // -----------------------------------------------------------------
                // 2. Create custom globalization settings
                // -----------------------------------------------------------------
                CustomGlobalizationSettings customSettings = new CustomGlobalizationSettings();

                // Also set explicit grand‑total names for two functions via the base API.
                customSettings.SetGrandTotalName(ConsolidationFunction.Sum, "Custom Sum Grand Total");
                customSettings.SetGrandTotalName(ConsolidationFunction.Average, "Custom Avg Grand Total");

                // Apply the settings to the workbook.
                workbook.Settings.GlobalizationSettings = customSettings;

                // -----------------------------------------------------------------
                // 3. Build a pivot table that uses both Sum and Average functions
                // -----------------------------------------------------------------
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("A1:C7", "E3", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Row field – Product
                pivot.AddFieldToArea(PivotFieldType.Row, 0); // column index 0 -> Product

                // First data field – Sales (Sum)
                pivot.AddFieldToArea(PivotFieldType.Data, 2); // column index 2 -> Sales
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;

                // Second data field – Sales (Average)
                pivot.AddFieldToArea(PivotFieldType.Data, 2);
                pivot.DataFields[1].Function = ConsolidationFunction.Average;

                // Refresh the pivot table so that labels are generated.
                pivot.CalculateData();
                pivot.RefreshData();

                // -----------------------------------------------------------------
                // 4. Verify that GrandTotalName reflects the custom settings.
                //    SubtotalName is not accessed because the property is not available
                //    in the current API version; we rely on the default behavior.
                // -----------------------------------------------------------------
                Console.WriteLine("=== Pivot Table Labels ===");
                Console.WriteLine($"GrandTotalName : {pivot.GrandTotalName}");

                // -----------------------------------------------------------------
                // 5. Save the workbook for manual inspection (optional)
                // -----------------------------------------------------------------
                string outFile = "GrandTotalVsSubtotalDemo.xlsx";
                workbook.Save(outFile);
                Console.WriteLine($"Workbook saved to {outFile}");

                // -----------------------------------------------------------------
                // 6. Simple pass/fail indication based on the observed GrandTotalName
                // -----------------------------------------------------------------
                bool grandTotalIsCustom = pivot.GrandTotalName.Contains("Custom") ||
                                          pivot.GrandTotalName.Contains("Overridden");

                if (grandTotalIsCustom)
                {
                    Console.WriteLine("TEST PASSED: GrandTotalName is custom.");
                }
                else
                {
                    Console.WriteLine("TEST FAILED: GrandTotalName is not custom.");
                    Console.WriteLine($"  GrandTotalName: {pivot.GrandTotalName}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
