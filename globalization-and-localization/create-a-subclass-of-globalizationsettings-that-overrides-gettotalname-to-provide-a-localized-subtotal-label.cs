// Title: How to subclass GlobalizationSettings in C# to provide custom subtotal labels for Aspose.Cells pivot tables
// Common Searches: C# Aspose.Cells custom GlobalizationSettings subclass for pivot table subtotal text | override GetTotalName to change subtotal label in Aspose.Cells pivot tables | localize pivot table total names in Aspose.Cells using Russian language | Aspose.Cells GlobalizationSettings GetTotalName example C# | customize consolidation function labels in Aspose.Cells workbook | set custom subtotal caption for Sum function in Aspose.Cells pivot
// Tags: custom GlobalizationSettings subclass Aspose.Cells | override GetTotalName method C# | pivot table subtotal label localization | Russian subtotal caption Aspose.Cells | ConsolidationFunction label customization | Aspose.Cells workbook globalization settings

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGlobalizationDemo
{
    // Custom globalization settings that provide a localized subtotal label.
    // The example defines a CustomGlobalizationSettings class that inherits from GlobalizationSettings and overrides GetTotalName to return Russian‑language strings for each ConsolidationFunction. The subclass is assigned to a workbook's GlobalizationSettings, causing pivot tables to display the customized subtotal labels.
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        // Override GetTotalName to return a custom label for each consolidation function.
        public override string GetTotalName(ConsolidationFunction functionType)
        {
            // You can customize the returned string for any function you need.
            // Here we provide a Russian‑language label for the "Sum" function as an example.
            switch (functionType)
            {
                case ConsolidationFunction.Sum:
                    return "Подытог (Сумма)";
                case ConsolidationFunction.Average:
                    return "Подытог (Среднее)";
                case ConsolidationFunction.Count:
                    return "Подытог (Количество)";
                case ConsolidationFunction.Max:
                    return "Подытог (Максимум)";
                case ConsolidationFunction.Min:
                    return "Подытог (Минимум)";
                case ConsolidationFunction.Product:
                    return "Подытог (Произведение)";
                case ConsolidationFunction.StdDev:
                    return "Подытог (СтдОткл)";
                case ConsolidationFunction.Var:
                    return "Подытог (Дисперсия)";
                default:
                    // Fallback to the base implementation for any unhandled function.
                    return base.GetTotalName(functionType);
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data.
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("Apples");
                cells["B2"].PutValue(120);
                cells["A3"].PutValue("Bananas");
                cells["B3"].PutValue(80);
                cells["A4"].PutValue("Cherries");
                cells["B4"].PutValue(150);

                // Add a pivot table to demonstrate the subtotal label.
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add("A1:B4", "D1", "PivotTable1");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // Configure the pivot table: Category as row field, Value as data field.
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);   // Category column.
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);  // Value column.

                // Set the data field function to Sum (default) – this will trigger the subtotal label.
                pivotTable.DataFields[0].Function = ConsolidationFunction.Sum;

                // Apply custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Refresh and calculate the pivot table so that the subtotal appears.
                pivotTable.RefreshData();               // Obsolete but still functional.
                pivotTable.CalculateData();

                // Retrieve and display the custom subtotal label using the overridden method.
                string subtotalLabel = ((CustomGlobalizationSettings)workbook.Settings.GlobalizationSettings)
                                        .GetTotalName(ConsolidationFunction.Sum);
                Console.WriteLine($"Custom subtotal label for Sum: {subtotalLabel}");

                // Save the workbook to verify the result visually.
                string outputPath = "CustomSubtotalDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception is written to the console – no failures are hidden.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
