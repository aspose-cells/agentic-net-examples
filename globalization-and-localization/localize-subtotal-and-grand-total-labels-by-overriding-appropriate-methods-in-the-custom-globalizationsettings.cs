// Title: How to localize subtotal and grand total labels in Aspose.Cells pivot tables using C# custom GlobalizationSettings
// Common Searches: C# Aspose.Cells pivot table custom subtotal label localization | override GetTotalName and GetGrandTotalName for Russian totals in Excel pivot | apply SettableGlobalizationSettings to change pivot table total text in .NET | example of localizing subtotal and grand total names in generated XLSX with Aspose.Cells | Aspose.Cells pivot table total name customization using custom globalization settings
// Tags: implement SettableGlobalizationSettings for pivot total localization | localize subtotal and grand total text in Aspose.Cells | override GetTotalName method C# | override GetGrandTotalName method C# | Russian labels for Excel pivot totals | Aspose.Cells pivot table globalization example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGlobalizationDemo
{
    // Custom globalization settings that localize subtotal and grand total labels.
    // The example shows how to create a CustomGlobalizationSettings class that inherits from SettableGlobalizationSettings and overrides GetTotalName and GetGrandTotalName to return Russian strings for Sum and Average subtotals and grand totals. It builds a workbook, adds sample data, creates a pivot table with Sum and Average aggregations, assigns the custom globalization settings to the workbook, refreshes the pivot cache, saves the workbook as an XLSX file, and prints the localized total names to the console.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        // Provide localized subtotal names for specific consolidation functions.
        public override string GetTotalName(ConsolidationFunction functionType)
        {
            return functionType switch
            {
                ConsolidationFunction.Sum => "Сумма Подытог",          // Russian for "Sum Subtotal"
                ConsolidationFunction.Average => "Среднее Подытог",    // Russian for "Average Subtotal"
                _ => base.GetTotalName(functionType),
            };
        }

        // Provide localized grand total names for specific consolidation functions.
        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            return functionType switch
            {
                ConsolidationFunction.Sum => "Сумма Итого",            // Russian for "Sum Grand Total"
                ConsolidationFunction.Average => "Среднее Итого",    // Russian for "Average Grand Total"
                _ => base.GetGrandTotalName(functionType),
            };
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                var workbook = new Workbook();
                var worksheet = workbook.Worksheets[0];
                var cells = worksheet.Cells;

                // Populate sample data for the pivot table.
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue("North");
                cells["C2"].PutValue(1200);

                cells["A3"].PutValue("Apple");
                cells["B3"].PutValue("South");
                cells["C3"].PutValue(850);

                cells["A4"].PutValue("Orange");
                cells["B4"].PutValue("North");
                cells["C4"].PutValue(950);

                cells["A5"].PutValue("Orange");
                cells["B5"].PutValue("South");
                cells["C5"].PutValue(1100);

                // Create a pivot table that will use the data range A1:C5.
                var pivotTables = worksheet.PivotTables;
                // Using the obsolete overload is acceptable; it still works.
                int pivotIndex = pivotTables.Add("A1:C5", "E3", "PivotTable1");
                var pivotTable = pivotTables[pivotIndex];

                // Add "Product" as a row field.
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0); // Column index 0 = Product

                // Add "Sales" as a data field with Sum aggregation.
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2); // Column index 2 = Sales
                pivotTable.DataFields[0].Function = ConsolidationFunction.Sum;

                // Add a second data field with Average aggregation.
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);
                pivotTable.DataFields[1].Function = ConsolidationFunction.Average;

                // Apply the custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Refresh the pivot cache and recalculate the pivot table.
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // Save the workbook to verify the result.
                string outputPath = "LocalizedPivotTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // Retrieve the globalization settings instance for displaying localized names.
                var gs = workbook.Settings.GlobalizationSettings as SettableGlobalizationSettings;

                Console.WriteLine("Localized Subtotal and Grand Total labels:");
                Console.WriteLine($"Subtotal (Sum)   : {gs?.GetTotalName(ConsolidationFunction.Sum)}");
                Console.WriteLine($"Grand Total (Sum): {gs?.GetGrandTotalName(ConsolidationFunction.Sum)}");
                Console.WriteLine($"Subtotal (Avg)   : {gs?.GetTotalName(ConsolidationFunction.Average)}");
                Console.WriteLine($"Grand Total (Avg): {gs?.GetGrandTotalName(ConsolidationFunction.Average)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
