// Title: C# unit test to verify Aspose.Cells ChartChineseSettings returns correct Chinese title and legend strings
// Common Searches: how to write a unit test for ChartChineseSettings GetChartTitleName in Aspose.Cells C# | Aspose.Cells verify Chinese chart title localization with custom ChartGlobalizationSettings | C# test for GetLegendIncreaseName returning Chinese string in Aspose.Cells charts | example unit test for custom chart globalization Chinese strings using Aspose.Cells
// Tags: Aspose.Cells chart Chinese globalization unit test | validate chart title localization Aspose.Cells C# | custom ChartGlobalizationSettings Chinese strings verification | unit testing Aspose.Cells chart legend label | C# Aspose.Cells chart localization example

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartChineseSettingsTest
{
    // Simple test helper
    // The example defines a ChartChineseSettings class that overrides GetChartTitleName and GetLegendIncreaseName to return Chinese strings, and provides a ChartChineseSettingsTests class with a VerifyChartChineseStrings method that asserts the returned values match the expected Chinese text. A simple SimpleAssert helper is used for assertions, and the Main method runs the test, creates a workbook with a column chart, displays the localized strings, and saves the file.
    public static class SimpleAssert
    {
        public static void AreEqual(string expected, string actual, string message = null)
        {
            if (!string.Equals(expected, actual, StringComparison.Ordinal))
            {
                throw new Exception($"Assertion Failed: Expected \"{expected}\", Actual \"{actual}\". {message}");
            }
        }
    }

    // Custom Chinese globalization settings for charts
    public class ChartChineseSettings : ChartGlobalizationSettings
    {
        // Returns the Chinese name for the chart title
        public override string GetChartTitleName()
        {
            return "图表标题";
        }

        // Returns the Chinese name for the legend increase label
        public override string GetLegendIncreaseName()
        {
            return "递增";
        }
    }

    // Unit test class for ChartChineseSettings
    public class ChartChineseSettingsTests
    {
        // Expected Chinese strings according to Aspose.Cells documentation
        private const string ExpectedChartTitleName = "图表标题";
        private const string ExpectedLegendIncreaseName = "递增";

        public void VerifyChartChineseStrings()
        {
            // Create an instance of the Chinese globalization settings for charts
            ChartChineseSettings chineseSettings = new ChartChineseSettings();

            // Retrieve the localized strings
            string chartTitleName = chineseSettings.GetChartTitleName();
            string legendIncreaseName = chineseSettings.GetLegendIncreaseName();

            // Verify that the returned strings match the expected Chinese values
            SimpleAssert.AreEqual(ExpectedChartTitleName, chartTitleName,
                "Chart title name does not match the expected Chinese string.");

            SimpleAssert.AreEqual(ExpectedLegendIncreaseName, legendIncreaseName,
                "Legend increase name does not match the expected Chinese string.");

            Console.WriteLine("All ChartChineseSettings assertions passed.");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Run the unit test
                var test = new ChartChineseSettingsTests();
                test.VerifyChartChineseStrings();

                // Demonstrate usage with an actual workbook and chart
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate some data
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["A2"].PutValue("A");
                ws.Cells["A3"].PutValue("B");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["B3"].PutValue(20);

                // Add a chart
                int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = ws.Charts[chartIdx];
                chart.NSeries.Add("B2:B3", true);
                chart.NSeries.CategoryData = "A2:A3";

                // Use the custom Chinese settings to retrieve localized strings
                ChartChineseSettings chineseSettings = new ChartChineseSettings();
                string chartTitle = chineseSettings.GetChartTitleName();
                string legendIncrease = chineseSettings.GetLegendIncreaseName();

                Console.WriteLine($"Chart Title (Chinese): {chartTitle}");
                Console.WriteLine($"Legend Increase (Chinese): {legendIncrease}");

                // Save the workbook (optional, demonstrates that the chart can be saved)
                string outputPath = "ChartChineseSettingsDemo.xlsx";
                wb.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
                Environment.Exit(1);
            }
        }
    }
}
