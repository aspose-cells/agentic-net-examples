// Title: How to subclass GlobalizationSettings and override GetTotalName to provide custom subtotal labels in Aspose.Cells pivot tables (C#)
// Common Searches: C# Aspose.Cells custom GlobalizationSettings to change pivot table subtotal text | override GetTotalName for Russian subtotal labels in Aspose.Cells pivot tables | example of localized total names in Aspose.Cells using a GlobalizationSettings subclass | display custom language subtotal rows in an Aspose.Cells pivot table | Aspose.Cells pivot table subtotal label localization with custom settings | set custom subtotal names for Sum, Average, Count in an Aspose.Cells workbook
// Tags: custom GlobalizationSettings subclass for Aspose.Cells | GetTotalName override for pivot subtotal localization | localized subtotal labels in Excel pivot tables using C# | Russian language subtotal names in Aspose.Cells | Aspose.Cells custom total name implementation | pivot table subtotal text customization with Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsCustomGlobalization
{
    // Custom globalization settings that provides localized subtotal labels.
    // The example defines a CustomGlobalizationSettings class that inherits from GlobalizationSettings and overrides GetTotalName to return Russian strings for common subtotal functions (Sum, Average, Count, Max, Min). The custom settings are applied to a Workbook, a pivot table is created, refreshed, and calculated, and the workbook is saved as CustomGlobalization_Subtotal.xlsx, demonstrating how to localize pivot table subtotal labels in Aspose.Cells for .NET.
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        // Override the method that returns the name for a specific total/subtotal function.
        public override string GetTotalName(ConsolidationFunction functionType)
        {
            // Provide custom names for a few common functions.
            // These examples use Russian language strings, but you can replace them with any localization.
            switch (functionType)
            {
                case ConsolidationFunction.Sum:
                    return "Подытог Сумма";
                case ConsolidationFunction.Average:
                    return "Подытог Среднее";
                case ConsolidationFunction.Count:
                    return "Подытог Кол‑во";
                case ConsolidationFunction.Max:
                    return "Подытог Макс";
                case ConsolidationFunction.Min:
                    return "Подытог Мин";
                default:
                    // Fallback to the default implementation if the function is not handled.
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

                // Populate sample data for the pivot table.
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                cells["A2"].PutValue("Fruits");
                cells["B2"].PutValue("Apple");
                cells["C2"].PutValue(120);

                cells["A3"].PutValue("Fruits");
                cells["B3"].PutValue("Banana");
                cells["C3"].PutValue(80);

                cells["A4"].PutValue("Vegetables");
                cells["B4"].PutValue("Carrot");
                cells["C4"].PutValue(150);

                cells["A5"].PutValue("Vegetables");
                cells["B5"].PutValue("Tomato");
                cells["C5"].PutValue(200);

                // Apply the custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Create a pivot table that will display subtotals.
                PivotTableCollection pivots = sheet.PivotTables;

                // Use the non‑obsolete overload with options.
                var options = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable pivot = pivots.Add("A1:C5", 0, 4, options); // Destination cell E1 (row 0, column 4)

                // Add fields to the pivot table.
                pivot.AddFieldToArea(PivotFieldType.Row, 0);   // Category
                pivot.AddFieldToArea(PivotFieldType.Data, 2);  // Sales

                // Set the data field to use the Sum function (default) – subtotals are shown automatically.
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;

                // Refresh the pivot cache and calculate the pivot data.
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook.
                string outFile = "CustomGlobalization_Subtotal.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outFile}'.");
                Console.WriteLine("Open the file and verify that the subtotal row label is displayed in the custom language.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
