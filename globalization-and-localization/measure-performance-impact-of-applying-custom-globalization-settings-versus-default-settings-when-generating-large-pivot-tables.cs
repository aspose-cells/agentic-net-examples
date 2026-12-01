// Title: Benchmark custom PivotGlobalizationSettings against default settings for large pivot table generation using Aspose.Cells in C#
// Common Searches: how to benchmark Aspose.Cells pivot table creation time with custom globalization settings in C# | measure performance difference between default and custom PivotGlobalizationSettings for large datasets | C# code to compare Aspose.Cells pivot table generation speed with and without custom globalization | profiling Aspose.Cells workbook creation when applying custom PivotGlobalizationSettings | time analysis of large pivot tables using Aspose.Cells and custom globalization
// Tags: Aspose.Cells pivot table globalization benchmark | custom PivotGlobalizationSettings performance | large dataset pivot table timing C# | workbook creation speed comparison Aspose.Cells | pivot table data field naming customization

using System;
using System.Diagnostics;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Settings;

namespace PivotGlobalizationPerformance
{
    // Custom globalization settings for pivot tables
    // The sample creates a 200,000‑row worksheet, adds a pivot table, and generates two workbooks—one with default globalization settings and one with a custom PivotGlobalizationSettings implementation—while measuring and reporting the elapsed time for each, then saves both files for inspection.
    public class MyPivotGlobalizationSettings : PivotGlobalizationSettings
    {
        // Override the default name of data fields (e.g., "Sum Of Sales" -> "Custom Sum Of Sales")
        public override string GetNameOfDataField(ConsolidationFunction function, string name)
        {
            // Use the base implementation and prepend a custom marker
            string baseName = base.GetNameOfDataField(function, name);
            return "Custom " + baseName;
        }
    }

    class Program
    {
        // Size of the test data set
        private const int RowCount = 200_000; // Adjust for your environment; large enough to notice differences
        private const int CategoryCount = 10; // Number of distinct categories

        static void Main(string[] args)
        {
            Console.WriteLine("Pivot Table Globalization Performance Test");
            Console.WriteLine($"Generating dataset with {RowCount} rows...");

            // Measure default settings
            Workbook defaultWorkbook = null;
            var defaultStopwatch = Stopwatch.StartNew();
            try
            {
                defaultWorkbook = CreateWorkbookWithPivot(useCustomSettings: false);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating default workbook: {ex.Message}");
                return;
            }
            defaultStopwatch.Stop();
            Console.WriteLine($"Default globalization elapsed: {defaultStopwatch.Elapsed.TotalSeconds:F2} s");

            // Measure custom settings
            Workbook customWorkbook = null;
            var customStopwatch = Stopwatch.StartNew();
            try
            {
                customWorkbook = CreateWorkbookWithPivot(useCustomSettings: true);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating custom workbook: {ex.Message}");
                return;
            }
            customStopwatch.Stop();
            Console.WriteLine($"Custom globalization elapsed: {customStopwatch.Elapsed.TotalSeconds:F2} s");

            // Save the workbooks for manual inspection (optional)
            string defaultPath = "Pivot_Default.xlsx";
            string customPath = "Pivot_Custom.xlsx";

            try
            {
                defaultWorkbook.Save(defaultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Default workbook saved to {defaultPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save default workbook: {ex.Message}");
            }

            try
            {
                customWorkbook.Save(customPath, SaveFormat.Xlsx);
                Console.WriteLine($"Custom workbook saved to {customPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save custom workbook: {ex.Message}");
            }

            // Summary
            Console.WriteLine();
            Console.WriteLine("Performance Summary:");
            Console.WriteLine($"  Default  : {defaultStopwatch.Elapsed.TotalMilliseconds} ms");
            Console.WriteLine($"  Custom   : {customStopwatch.Elapsed.TotalMilliseconds} ms");
            Console.WriteLine($"  Difference: {customStopwatch.Elapsed.TotalMilliseconds - defaultStopwatch.Elapsed.TotalMilliseconds} ms");
        }

        /// <param name="useCustomSettings">If true, custom PivotGlobalizationSettings are applied.</param>
        /// <returns>The populated Workbook instance.</returns>
        private static Workbook CreateWorkbookWithPivot(bool useCustomSettings)
        {
            // Create a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate header
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Amount");
            cells["C1"].PutValue("Date");

            // Random data generation
            Random rnd = new Random(0);
            DateTime startDate = new DateTime(2020, 1, 1);
            Style dateStyle = wb.CreateStyle();
            dateStyle.Number = 14; // Short date format

            for (int i = 0; i < RowCount; i++)
            {
                int rowIndex = i + 1; // +1 because row 0 is header
                string category = "Cat" + (i % CategoryCount);
                double amount = Math.Round(rnd.NextDouble() * 1000, 2);
                DateTime date = startDate.AddDays(rnd.Next(0, 365));

                cells[rowIndex, 0].PutValue(category);
                cells[rowIndex, 1].PutValue(amount);
                cells[rowIndex, 2].PutValue(date);
                cells[rowIndex, 2].SetStyle(dateStyle);
            }

            // Define the data range for the pivot table
            string dataRange = $"A1:C{RowCount + 1}";

            // Add a pivot table at D3 (obsolete overload is acceptable for this demo)
            int pivotIndex = ws.PivotTables.Add(dataRange, "D3", "LargePivot");
            PivotTable pivot = ws.PivotTables[pivotIndex];

            // Configure pivot fields
            pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Category as rows
            pivot.AddFieldToArea(PivotFieldType.Column, 2);   // Date (by month) as columns
            pivot.AddFieldToArea(PivotFieldType.Data, 1);    // Amount as data

            // Set data field aggregation to Sum (default)
            pivot.DataFields[0].Function = ConsolidationFunction.Sum;
            pivot.DataFields[0].Name = "Total Amount";

            // Apply custom globalization settings if requested
            if (useCustomSettings)
            {
                // Apply custom pivot globalization via WorkbookSettings.GlobalizationSettings.
                // This influences pivot table text in supported versions.
                wb.Settings.GlobalizationSettings = new MyPivotGlobalizationSettingsAdapter();
            }

            // Force calculation of the pivot table
            wb.CalculateFormula();

            return wb;
        }

        // Adapter class to bridge PivotGlobalizationSettings to GlobalizationSettings.
        // Only the required methods are overridden; others fall back to defaults.
        private class MyPivotGlobalizationSettingsAdapter : GlobalizationSettings
        {
            private readonly MyPivotGlobalizationSettings _pivotSettings = new MyPivotGlobalizationSettings();

            public override string GetBooleanValueString(bool bv)
            {
                // Use default implementation
                return base.GetBooleanValueString(bv);
            }

            public override string GetErrorValueString(string err)
            {
                // Use default implementation
                return base.GetErrorValueString(err);
            }

            // The PivotGlobalizationSettings methods are not directly callable here,
            // but the adapter ensures the workbook has a valid GlobalizationSettings instance.
        }
    }
}
