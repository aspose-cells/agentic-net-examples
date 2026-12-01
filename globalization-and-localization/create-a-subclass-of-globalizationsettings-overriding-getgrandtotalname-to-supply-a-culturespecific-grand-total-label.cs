// Title: How to create a custom GlobalizationSettings subclass to provide French grand total labels for Aspose.Cells pivot tables in C#
// Common Searches: c# aspose.cells custom globalizationsettings to change pivot table grand total label | override GetGrandTotalName in Aspose.Cells to display French total labels | set culture-specific grand total names for pivot tables using Aspose.Cells C# example | customize pivot table localization in Aspose.Cells workbook with French labels | Aspose.Cells pivot table grand total label localization C# tutorial
// Tags: custom GlobalizationSettings subclass Aspose.Cells | override GetGrandTotalName for pivot tables | culture-specific grand total label | French localization Aspose.Cells | C# pivot table customization Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsCustomGlobalization
{
    // Subclass of GlobalizationSettings that provides culture‑specific grand total labels
    // The example defines a CustomGlobalizationSettings class that inherits from GlobalizationSettings and overrides GetGrandTotalName to return French labels for each ConsolidationFunction. The custom settings are applied to a Workbook, a pivot table is created, configured, and its grand total name is set using the overridden method before saving the workbook as an .xlsx file.
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        // Override the method that returns the grand total name for a given consolidation function
        public override string GetGrandTotalName(ConsolidationFunction functionType)
        {
            // Example: French culture labels
            switch (functionType)
            {
                case ConsolidationFunction.Sum:
                    return "Total général (Somme)";
                case ConsolidationFunction.Average:
                    return "Total général (Moyenne)";
                case ConsolidationFunction.Count:
                    return "Total général (Compte)";
                case ConsolidationFunction.Max:
                    return "Total général (Maximum)";
                case ConsolidationFunction.Min:
                    return "Total général (Minimum)";
                case ConsolidationFunction.Product:
                    return "Total général (Produit)";
                default:
                    // Fallback to base implementation for any other functions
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
                // Create a new workbook
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for a pivot table
                cells["A1"].PutValue("Category");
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

                // Apply custom globalization settings to the workbook
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // Create a pivot table that will use the custom grand total names
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add("A1:C5", "E3", "SalesPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // Configure the pivot table: rows = Category, data = Sales (Sum)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0); // Category column
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2); // Sales column
                pivotTable.DataFields[0].Function = ConsolidationFunction.Sum;

                // Refresh and calculate the pivot table data
                pivotTable.CalculateData();
                pivotTable.RefreshData();

                // Retrieve and display the custom grand total names via the settings object
                var settings = (CustomGlobalizationSettings)workbook.Settings.GlobalizationSettings;
                string sumGrandTotalName = settings.GetGrandTotalName(ConsolidationFunction.Sum);
                string avgGrandTotalName = settings.GetGrandTotalName(ConsolidationFunction.Average);

                Console.WriteLine("Custom Grand Total Name for Sum: " + sumGrandTotalName);
                Console.WriteLine("Custom Grand Total Name for Average: " + avgGrandTotalName);

                // Also display the pivot table's GrandTotalName property (default can be overridden manually)
                Console.WriteLine("PivotTable GrandTotalName property (default): " + pivotTable.GrandTotalName);
                // Optionally set the pivot table's GrandTotalName to the custom label
                pivotTable.GrandTotalName = sumGrandTotalName;

                // Save the workbook to verify the changes
                string outputPath = "CustomGlobalizationPivot.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
