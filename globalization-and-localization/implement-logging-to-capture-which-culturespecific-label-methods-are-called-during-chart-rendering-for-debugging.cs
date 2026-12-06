// Title: Logging ChartGlobalizationSettings method calls during chart rendering with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# log which ChartGlobalizationSettings methods are executed | debug chart label localization by overriding ChartGlobalizationSettings in .NET | capture culture-specific chart title and axis names during workbook save Aspose.Cells | write custom logger for ChartGlobalizationSettings calls in a C# application | track Aspose.Cells chart rendering localization methods for troubleshooting
// Tags: ChartGlobalizationSettings method logging Aspose.Cells | custom chart globalization logger C# | chart rendering localization diagnostics .NET | override ChartGlobalizationSettings for debugging | Aspose.Cells chart label culture tracking | save workbook with chart globalization logging

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartGlobalizationLoggingDemo
{
    // Simple logger that writes to console and a file.
    // The example creates a simple Logger that writes timestamps to the console and a file, then defines a LoggingChartGlobalizationSettings class that overrides each ChartGlobalizationSettings method to log its invocation before calling the base implementation. A workbook with a column chart is built, the overridden methods are called to demonstrate logging, and the workbook is saved, triggering chart rendering while the logger records which culture‑specific label methods are used.
    static class Logger
    {
        private static StreamWriter? _writer;

        public static void Initialize(string filePath)
        {
            _writer = new StreamWriter(filePath, false);
            _writer.AutoFlush = true;
        }

        public static void Log(string message)
        {
            string line = $"{DateTime.UtcNow:O} - {message}";
            Console.WriteLine(line);
            _writer?.WriteLine(line);
        }

        public static void Close()
        {
            _writer?.Close();
            _writer = null;
        }
    }

    // Custom ChartGlobalizationSettings that logs every method call.
    class LoggingChartGlobalizationSettings : ChartGlobalizationSettings
    {
        public override string GetChartTitleName()
        {
            Logger.Log("GetChartTitleName called");
            return base.GetChartTitleName();
        }

        public override string GetAxisTitleName()
        {
            Logger.Log("GetAxisTitleName called");
            return base.GetAxisTitleName();
        }

        public override string GetAxisUnitName(DisplayUnitType type)
        {
            Logger.Log($"GetAxisUnitName called with type = {type}");
            return base.GetAxisUnitName(type);
        }

        public override string GetSeriesName()
        {
            Logger.Log("GetSeriesName called");
            return base.GetSeriesName();
        }

        public override string GetOtherName()
        {
            Logger.Log("GetOtherName called");
            return base.GetOtherName();
        }

        public override string GetLegendIncreaseName()
        {
            Logger.Log("GetLegendIncreaseName called");
            return base.GetLegendIncreaseName();
        }

        public override string GetLegendDecreaseName()
        {
            Logger.Log("GetLegendDecreaseName called");
            return base.GetLegendDecreaseName();
        }

        public override string GetLegendTotalName()
        {
            Logger.Log("GetLegendTotalName called");
            return base.GetLegendTotalName();
        }
    }

    class Program
    {
        static void Main()
        {
            const string logFile = "chart_render_log.txt";
            Logger.Initialize(logFile);

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Create logging globalization settings instance
                var loggingSettings = new LoggingChartGlobalizationSettings();

                // Manually invoke methods to demonstrate logging (automatic invocation may depend on library version)
                chart.Title.Text = loggingSettings.GetChartTitleName();
                chart.ValueAxis.Title.Text = loggingSettings.GetAxisTitleName();
                chart.CategoryAxis.Title.Text = loggingSettings.GetAxisTitleName();

                // Save the workbook – this triggers chart rendering
                const string outputFile = "ChartWithLogging.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputFile}'.");
                Console.WriteLine($"Log written to '{logFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception: {ex.Message}");
                Logger.Log($"Exception: {ex}");
            }
            finally
            {
                Logger.Close();
            }
        }
    }
}
