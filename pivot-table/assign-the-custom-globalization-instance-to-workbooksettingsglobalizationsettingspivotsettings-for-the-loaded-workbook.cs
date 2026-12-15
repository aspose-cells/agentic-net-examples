// Title: Assign a custom PivotGlobalizationSettings instance to Workbook.Settings.GlobalizationSettings.PivotSettings using Aspose.Cells for .NET
// Common Searches: C# set custom pivot table globalization settings in Aspose.Cells workbook | Aspose.Cells assign PivotGlobalizationSettings to workbook Settings | override Grand Total and All labels in Aspose.Cells pivot tables C# | customize pivot table text labels with Aspose.Cells .NET | apply custom PivotGlobalizationSettings before saving workbook in Aspose.Cells
// Tags: custom pivot globalization settings | set PivotGlobalizationSettings on workbook | override grand total text pivot table | (All) label customization Aspose.Cells | pivot table localization .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Settings;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotGlobalizationDemo
{
    // Custom globalization settings for pivot tables.
    // The example loads or creates an Excel workbook, assigns a CustomPivotGlobalizationSettings object to workbook.Settings.GlobalizationSettings.PivotSettings, optionally creates a pivot table to demonstrate the overridden "Grand Total" and "(All)" labels, and saves the workbook with the custom globalization applied.
    public class CustomPivotGlobalizationSettings : PivotGlobalizationSettings
    {
        // Change the text displayed for "Grand Total"
        public override string GetTextOfGrandTotal()
        {
            return "TOTAL GENERAL";
        }

        // Change the text displayed for "(All)"
        public override string GetTextOfAll()
        {
            return "TODOS";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output_custom_pivot_globalization.xlsx";

            // Load the workbook (create a new one if the file does not exist)
            Workbook workbook;
            try
            {
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Workbook loaded successfully from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load or create workbook: {ex.Message}");
                return;
            }

            // Ensure the workbook has at least one worksheet.
            if (workbook.Worksheets.Count == 0)
            {
                Console.WriteLine("The workbook does not contain any worksheets.");
                return;
            }

            // Assign the custom pivot globalization settings.
            try
            {
                workbook.Settings.GlobalizationSettings.PivotSettings = new CustomPivotGlobalizationSettings();
                Console.WriteLine("Custom PivotGlobalizationSettings assigned successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to assign custom pivot globalization settings: {ex.Message}");
                return;
            }

            // OPTIONAL: Demonstrate that the custom settings are used by creating a pivot table.
            try
            {
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data if the sheet is empty.
                if (sheet.Cells.MaxDataRow == 0 && sheet.Cells.MaxDataColumn == 0)
                {
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Amount");
                    sheet.Cells["A2"].PutValue("Fruit");
                    sheet.Cells["B2"].PutValue(120);
                    sheet.Cells["A3"].PutValue("Vegetable");
                    sheet.Cells["B3"].PutValue(80);
                    sheet.Cells["A4"].PutValue("Fruit");
                    sheet.Cells["B4"].PutValue(150);
                    sheet.Cells["A5"].PutValue("Vegetable");
                    sheet.Cells["B5"].PutValue(70);
                }

                // Add a pivot table at D1 (row 0, column 3).
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true // Preserve classic behavior.
                };
                PivotTable pivot = sheet.PivotTables.Add("A1:B5", 0, 3, options);

                // Configure the pivot table: rows = Category, data = Sum of Amount.
                pivot.AddFieldToArea(PivotFieldType.Row, 0);   // Column A (Category)
                pivot.AddFieldToArea(PivotFieldType.Data, 1); // Column B (Amount)

                // Refresh the pivot table to apply settings.
                pivot.RefreshData();
                pivot.CalculateData();

                Console.WriteLine("Pivot table created and refreshed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while creating or refreshing pivot table: {ex.Message}");
            }

            // Save the workbook with the custom settings.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
