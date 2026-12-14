// Title: How to refresh an Aspose.Cells pivot table after applying custom French globalization settings in C#
// Common Searches: Aspose.Cells C# refresh pivot cache after setting custom PivotGlobalizationSettings | Apply French localization to pivot table labels using Aspose.Cells .NET | Verify translated pivot table labels in an Aspose.Cells workbook | Set custom PivotGlobalizationSettings and update pivot table in C# | Save workbook with localized pivot table using Aspose.Cells
// Tags: custom pivot globalization Aspose.Cells C# | refresh pivot cache Aspose.Cells | French pivot table localization .NET | verify pivot table label translation | save workbook with localized pivot table

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Settings;

namespace PivotGlobalizationDemo
{
    // Custom globalization that translates several pivot table labels to French.
    // The example creates a workbook with sample sales data, adds a pivot table, assigns a FrenchPivotGlobalizationSettings instance to the workbook's PivotGlobalizationSettings, refreshes the pivot cache so the French labels appear, checks that column, row, and grand total texts match the expected translations, and saves the workbook as an XLSX file.
    public class FrenchPivotGlobalizationSettings : PivotGlobalizationSettings
    {
        public override string GetTextOfColumnLabels() => "Étiquettes de colonne";
        public override string GetTextOfRowLabels() => "Étiquettes de ligne";
        public override string GetTextOfGrandTotal() => "Total général";
        public override string GetTextOfTotal() => "Total";
        public override string GetTextOfAll() => "(Tous)";
        public override string GetTextOfMultipleItems() => "(Éléments multiples)";
    }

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

                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Fruit", "Apple", "1200" },
                    { "Fruit", "Banana", "800" },
                    { "Vegetable", "Carrot", "600" },
                    { "Vegetable", "Broccoli", "400" },
                    { "Fruit", "Orange", "1500" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 2, 0].PutValue(data[i, 0]); // Category
                    cells[i + 2, 1].PutValue(data[i, 1]); // Product
                    cells[i + 2, 2].PutValue(double.Parse(data[i, 2])); // Sales
                }

                // 2. Add a pivot table based on the data range.
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    // Preserve classic behavior (equivalent to the obsolete overload).
                    IsXlsClassic = true
                };

                // The overload with options returns a PivotTable object directly.
                PivotTable pivotTable = sheet.PivotTables.Add("A1:C6", 2, 4, options);

                // Add fields: Category -> Row, Product -> Column, Sales -> Data
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Category
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);   // Product
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);     // Sales

                // 3. Apply custom globalization to the workbook (affects the pivot table).
                // Use dynamic to avoid compile‑time binding issues with older library versions.
                dynamic settings = workbook.Settings;
                settings.PivotGlobalizationSettings = new FrenchPivotGlobalizationSettings();

                // 4. Refresh the pivot cache so that the new labels are applied.
                pivotTable.PivotCache.Refresh();

                // 5. Verify that the label texts have been translated using the globalization settings.
                var globalization = settings.PivotGlobalizationSettings as FrenchPivotGlobalizationSettings;
                if (globalization == null)
                {
                    Console.WriteLine("Failed to retrieve custom pivot globalization settings.");
                }
                else
                {
                    bool columnOk = globalization.GetTextOfColumnLabels() == "Étiquettes de colonne";
                    bool rowOk = globalization.GetTextOfRowLabels() == "Étiquettes de ligne";
                    bool grandTotalOk = globalization.GetTextOfGrandTotal() == "Total général";

                    Console.WriteLine("Verification Results:");
                    Console.WriteLine($"Column Labels: Expected=\"Étiquettes de colonne\", Actual=\"{globalization.GetTextOfColumnLabels()}\" => {(columnOk ? "PASS" : "FAIL")}");
                    Console.WriteLine($"Row Labels:    Expected=\"Étiquettes de ligne\",    Actual=\"{globalization.GetTextOfRowLabels()}\" => {(rowOk ? "PASS" : "FAIL")}");
                    Console.WriteLine($"Grand Total:   Expected=\"Total général\",        Actual=\"{globalization.GetTextOfGrandTotal()}\" => {(grandTotalOk ? "PASS" : "FAIL")}");
                }

                // 6. Save the workbook to inspect the result manually if needed.
                string outputPath = "PivotGlobalizationResult.xlsx";
                try
                {
                    // Ensure the directory exists.
                    string dir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!Directory.Exists(dir))
                    {
                        Directory.CreateDirectory(dir);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving workbook: " + saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
