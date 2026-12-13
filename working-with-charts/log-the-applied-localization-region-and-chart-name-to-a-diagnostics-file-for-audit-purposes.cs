// Title: Log the workbook's localization region and chart name to a diagnostics file with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# write localization region and chart name to a log file | record Excel chart name together with culture info using Aspose.Cells .NET | create audit log for workbook globalization settings and chart identifier in C# | save chart name and current culture to a text file with Aspose.Cells | log workbook culture and chart details for diagnostics in Aspose.Cells application
// Tags: Aspose.Cells chart name logging | Aspose.Cells localization region audit | C# write diagnostics file for Excel chart | Aspose.Cells workbook globalization settings | Aspose.Cells save workbook with audit log

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDiagnosticsDemo
{
    // The example creates a new workbook, captures the current .NET culture as the localization region, adds sample data, inserts a column chart, assigns a name to the chart (using the Name property or falling back to the title), and appends a log entry containing the region and chart name to a diagnostics.log file. The workbook is then saved as an XLSX file, and any exceptions are also recorded in the same log for audit purposes.
    class Program
    {
        // Path to the diagnostics log file
        private const string DiagnosticsFilePath = "diagnostics.log";

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and access the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Apply a known localization (globalization) setting
                // -----------------------------------------------------------------
                // For demonstration we simply use the current .NET culture.
                // In a real scenario you might assign a custom GlobalizationSettings
                // implementation to workbook.Settings.GlobalizationSettings.
                string localizationRegion = CultureInfo.CurrentCulture.Name; // e.g., "en-US"

                // (Optional) Example of assigning a custom globalization settings object
                // workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                // -----------------------------------------------------------------
                // 3. Add sample data for the chart
                // -----------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["A3"].PutValue("Orange");
                worksheet.Cells["A4"].PutValue("Banana");

                worksheet.Cells["B1"].PutValue("Sales");
                worksheet.Cells["B2"].PutValue(1200);
                worksheet.Cells["B3"].PutValue(800);
                worksheet.Cells["B4"].PutValue(1500);

                // -----------------------------------------------------------------
                // 4. Create a chart and give it a recognizable name
                // -----------------------------------------------------------------
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Assign a name to the chart (used for diagnostics)
                // The Chart class exposes a Name property in recent versions.
                // If the property is unavailable, the Title text can be used instead.
                string chartName = "SalesChart";
                try
                {
                    chart.Name = chartName; // Preferred way
                }
                catch
                {
                    // Fallback: use the chart title
                    chart.Title.Text = chartName;
                }

                // -----------------------------------------------------------------
                // 5. Log the applied localization region and chart name
                // -----------------------------------------------------------------
                LogDiagnostics(localizationRegion, chartName);

                // -----------------------------------------------------------------
                // 6. Save the workbook (optional, just to prove everything works)
                // -----------------------------------------------------------------
                string outputPath = "LocalizedChartDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Diagnostics written to '{DiagnosticsFilePath}'.");
            }
            catch (Exception ex)
            {
                // Ensure any unexpected error is also recorded
                File.AppendAllText(DiagnosticsFilePath,
                    $"[{DateTime.UtcNow:u}] ERROR: {ex.GetType().FullName} - {ex.Message}{Environment.NewLine}");
                Console.WriteLine("An error occurred. Details have been written to the diagnostics file.");
            }
        }

        /// <param name="region">The localization region applied (e.g., "en-US").</param>
        /// <param name="chartName">The name of the chart that was created.</param>
        private static void LogDiagnostics(string region, string chartName)
        {
            string logEntry = $"[{DateTime.UtcNow:u}] LocalizationRegion: {region}, ChartName: {chartName}{Environment.NewLine}";
            File.AppendAllText(DiagnosticsFilePath, logEntry);
        }

        // -----------------------------------------------------------------
        // Optional: a custom globalization settings class.
        // This demonstrates how you could extend GlobalizationSettings
        // if you need to control number/date formats per region.
        // -----------------------------------------------------------------
        // Uncomment and use if you need a custom implementation.
        /*
        private class CustomGlobalizationSettings : GlobalizationSettings
        {
            public override string GetNumberFormat(double value)
            {
                // Example: force invariant culture formatting
                return value.ToString(CultureInfo.InvariantCulture);
            }

            // Add other overrides as required for your localization scenario.
        }
        */
    }
}
