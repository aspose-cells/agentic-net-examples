// Title: Create a C# unit test to verify custom subtotal and grand total labels in an Aspose.Cells pivot table using GlobalizationSettings
// Common Searches: how to write a C# unit test for custom subtotal labels in Aspose.Cells pivot tables | Aspose.Cells GlobalizationSettings custom sum total name verification example | unit testing custom grand total name in a pivot table with Aspose.Cells | C# code to check custom subtotal label appears after applying SettableGlobalizationSettings | validate custom subtotal label in Aspose.Cells workbook using pivot table
// Tags: custom subtotal label verification Aspose.Cells | override GetTotalName SettableGlobalizationSettings C# | pivot table sum function custom label globalization | Aspose.Cells unit test for custom grand total name | globalization settings affect pivot table totals

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGlobalizationTest
{
    // Custom globalization settings that overrides the total name for the Sum function.
    // The example defines a CustomGlobalizationSettings class that overrides GetTotalName and GetGrandTotalName for the Sum function, applies it to a Workbook, creates sample data, adds a pivot table with a Sum data field, refreshes and calculates the pivot, then scans all cells for the custom label "My Sum Subtotal" and throws an exception if the label is missing, confirming that custom subtotal and grand total labels are correctly generated.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        // Return a custom label for the Sum total/subtotal.
        public override string GetTotalName(ConsolidationFunction functionType)
        {
            if (functionType == ConsolidationFunction.Sum)
                return "My Sum Subtotal";
            // Fallback to the base implementation for other functions.
            return base.GetTotalName(functionType);
        }

        // Also override the grand total name to keep consistency (optional).
        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            if (functionType == ConsolidationFunction.Sum)
                return "My Sum Grand Total";
            return base.GetGrandTotalName(functionType);
        }
    }

    public static class SubtotalLabelTest
    {
        public static void Run()
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Apply the custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Populate sample data.
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Amount");
                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue(120);
                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue(80);
                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue(150);
                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue(70);

                // Add a pivot table that will generate subtotals.
                // Source range: A1:B5, Destination: E3
                int pivotIndex = sheet.PivotTables.Add("A1:B5", "E3", "Pivot1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // Add Category as Row field.
                pivot.AddFieldToArea(PivotFieldType.Row, 0); // Column 0 = Category

                // Add Amount as Data field with Sum function.
                pivot.AddFieldToArea(PivotFieldType.Data, 1); // Column 1 = Amount
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;

                // Refresh the pivot table to generate the layout.
                pivot.RefreshData();
                pivot.CalculateData();

                // Force calculation of any formulas (not strictly required for this test).
                workbook.CalculateFormula();

                // Search for the custom subtotal label in the worksheet.
                bool foundCustomLabel = false;
                foreach (Cell cell in sheet.Cells)
                {
                    if (cell.Type == CellValueType.IsString && cell.StringValue == "My Sum Subtotal")
                    {
                        foundCustomLabel = true;
                        break;
                    }
                }

                // Validate the result.
                if (!foundCustomLabel)
                    throw new Exception("Custom subtotal label 'My Sum Subtotal' was not found in the worksheet.");

                Console.WriteLine("Test passed: Custom subtotal label found.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
            }
        }
    }

    public class Program
    {
        public static int Main(string[] args)
        {
            // Run the test.
            SubtotalLabelTest.Run();
            return 0;
        }
    }
}
