using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Settings;

namespace PivotGrandTotalLabelChanger
{
    // Custom globalization settings that override the default Grand Total text.
    public class CustomPivotGlobalizationSettings : PivotGlobalizationSettings
    {
        // Return the custom label you want to appear for Grand Total.
        public override string GetTextOfGrandTotal()
        {
            // You can change this string to any text you need.
            return "My Custom Grand Total";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the workbook that contains one or more pivot tables.
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Apply the custom globalization settings to all pivot tables.
                // ------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (PivotTable pt in sheet.PivotTables)
                    {
                        // Use reflection to set the globalization settings.
                        // This avoids compile‑time dependency on a property that may not exist
                        // in older Aspose.Cells versions.
                        PropertyInfo prop = pt.GetType().GetProperty("PivotTableGlobalizationSettings",
                            BindingFlags.Public | BindingFlags.Instance);
                        if (prop != null && prop.CanWrite)
                        {
                            prop.SetValue(pt, new CustomPivotGlobalizationSettings());
                        }
                        else
                        {
                            Console.WriteLine($"Warning: PivotTableGlobalizationSettings property not found on pivot table \"{pt.Name}\".");
                        }
                    }
                }

                // (Optional) Verify that the setting has been applied by iterating
                // through all pivot tables and printing the Grand Total text.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (PivotTable pt in sheet.PivotTables)
                    {
                        string grandTotalLabel = GetGrandTotalLabel(pt);
                        Console.WriteLine($"Worksheet \"{sheet.Name}\", PivotTable \"{pt.Name}\": Grand Total label = \"{grandTotalLabel}\"");
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        // Retrieves the Grand Total label using reflection to stay compatible with
        // different Aspose.Cells versions.
        private static string GetGrandTotalLabel(PivotTable pt)
        {
            try
            {
                PropertyInfo prop = pt.GetType().GetProperty("PivotTableGlobalizationSettings",
                    BindingFlags.Public | BindingFlags.Instance);
                if (prop != null && prop.CanRead)
                {
                    var settings = prop.GetValue(pt) as PivotGlobalizationSettings;
                    if (settings != null)
                    {
                        return settings.GetTextOfGrandTotal();
                    }
                }
            }
            catch
            {
                // Ignored – fallback to default text.
            }

            // Default label if custom settings are unavailable.
            return new PivotGlobalizationSettings().GetTextOfGrandTotal();
        }
    }
}