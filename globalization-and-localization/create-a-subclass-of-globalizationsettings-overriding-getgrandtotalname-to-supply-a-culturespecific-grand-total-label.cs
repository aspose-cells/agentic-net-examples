// Title: How to subclass GlobalizationSettings and override GetGrandTotalName for culture‑specific grand total labels in Aspose.Cells pivot tables (C#)
// Common Searches: Aspose.Cells C# override GetGrandTotalName to change pivot table grand total text | custom GlobalizationSettings example for French grand total labels in Aspose.Cells | set culture specific grand total name in Aspose.Cells pivot table using .NET | create pivot table with localized total labels in Aspose.Cells | provide custom grand total names for each ConsolidationFunction in Aspose.Cells | apply custom GlobalizationSettings to workbook before creating pivot table Aspose.Cells
// Tags: custom GlobalizationSettings subclass Aspose.Cells | override GetGrandTotalName C# | culture specific grand total label pivot table | localize pivot table totals Aspose.Cells | French grand total names Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGlobalizationDemo
{
    // Custom globalization settings that provide culture‑specific grand total names.
    // The example defines a CustomGlobalizationSettings class that inherits from GlobalizationSettings and overrides GetGrandTotalName to return French‑language labels for each ConsolidationFunction. The custom settings are assigned to a Workbook, and a pivot table is created that displays the localized grand total label.
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        // Override the method that returns the grand total label for a given consolidation function.
        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            // Example: French labels for common functions.
            switch (functionType)
            {
                case ConsolidationFunction.Sum:
                    return "Total (Somme)";
                case ConsolidationFunction.Average:
                    return "Total (Moyenne)";
                case ConsolidationFunction.Count:
                    return "Total (Nombre)";
                case ConsolidationFunction.Max:
                    return "Total (Maximum)";
                case ConsolidationFunction.Min:
                    return "Total (Minimum)";
                case ConsolidationFunction.Product:
                    return "Total (Produit)";
                case ConsolidationFunction.StdDev:
                    return "Total (Écart‑type)";
                case ConsolidationFunction.Var:
                    return "Total (Variance)";
                default:
                    // Fallback to the base implementation for any unhandled function.
                    return base.GetGrandTotalName(functionType);
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for a pivot table.
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                cells["A2"].PutValue("Laptop");
                cells["B2"].PutValue("North");
                cells["C2"].PutValue(1200);

                cells["A3"].PutValue("Laptop");
                cells["B3"].PutValue("South");
                cells["C3"].PutValue(1500);

                cells["A4"].PutValue("Phone");
                cells["B4"].PutValue("North");
                cells["C4"].PutValue(800);

                cells["A5"].PutValue("Phone");
                cells["B5"].PutValue("South");
                cells["C5"].PutValue(950);

                // Apply the custom globalization settings to the workbook.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Create a pivot table that will use the custom grand total names.
                PivotTableCollection pivotTables = sheet.PivotTables;
                var options = new PivotTableCreateOptions { IsXlsClassic = true };
                // Add the pivot table directly (the Add method returns a PivotTable instance in recent APIs).
                PivotTable pivot = pivotTables.Add("A1:C5", 2, 4, options);

                // Configure the pivot fields.
                pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Product
                pivot.AddFieldToArea(PivotFieldType.Column, 1);   // Region
                pivot.AddFieldToArea(PivotFieldType.Data, 2);     // Sales

                // Set the data field function to Sum (the grand total name for Sum will be used).
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;

                // Refresh the pivot cache and calculate data.
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Output the grand total name that the pivot table is using.
                Console.WriteLine("Grand Total label for Sum function: " + pivot.GrandTotalName);

                // Save the workbook so you can inspect the result manually if desired.
                string outputPath = "CustomGrandTotalPivot.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
