// Title: Verify default English chart titles and legend labels with ChartGlobalizationSettings in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# check default chart title when no globalization is applied | Get built‑in English legend names from ChartGlobalizationSettings in .NET | How to confirm default series name in an Excel chart using Aspose.Cells | Retrieve default chart localization strings with Aspose.Cells ChartGlobalizationSettings | Validate default English strings for chart title, series and legend in Aspose.Cells C# example | Aspose.Cells chart without globalization settings shows which default text
// Tags: ChartGlobalizationSettings default strings | Aspose.Cells chart localization verification | C# retrieve chart title string | Excel chart default legend labels Aspose.Cells | chart without globalization Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds sample data and a column chart without assigning any globalization settings, then uses ChartGlobalizationSettings to obtain the built‑in English strings for the chart title, series name, and legend entries. It verifies each string against the expected defaults, applies the verified text to the chart, and saves the file as DefaultEnglishChart.xlsx for visual confirmation.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Populate some sample data for the chart
        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["A2"].PutValue("A");
        sheet.Cells["A3"].PutValue("B");
        sheet.Cells["A4"].PutValue("C");

        sheet.Cells["B1"].PutValue("Value");
        sheet.Cells["B2"].PutValue(10);
        sheet.Cells["B3"].PutValue(20);
        sheet.Cells["B4"].PutValue(30);

        // Add a column chart (no globalization settings are assigned)
        int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
        Chart chart = sheet.Charts[chartIndex];
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // Use the default ChartGlobalizationSettings (which provides English strings)
        ChartGlobalizationSettings defaultSettings = new ChartGlobalizationSettings();

        // Expected English strings (as defined by Aspose.Cells)
        const string ExpectedChartTitle = "Chart Title";
        const string ExpectedSeriesName = "Series";
        const string ExpectedLegendIncrease = "Increase";
        const string ExpectedLegendDecrease = "Decrease";
        const string ExpectedLegendTotal = "Total";
        const string ExpectedOther = "Other";

        // Retrieve the actual strings from the default settings
        string actualChartTitle = defaultSettings.GetChartTitleName();
        string actualSeriesName = defaultSettings.GetSeriesName();
        string actualLegendIncrease = defaultSettings.GetLegendIncreaseName();
        string actualLegendDecrease = defaultSettings.GetLegendDecreaseName();
        string actualLegendTotal = defaultSettings.GetLegendTotalName();
        string actualOther = defaultSettings.GetOtherName();

        // Simple verification helper
        void Verify(string name, string expected, string actual)
        {
            if (expected.Equals(actual, StringComparison.Ordinal))
                Console.WriteLine($"{name} verification passed: \"{actual}\"");
            else
                Console.WriteLine($"{name} verification FAILED. Expected \"{expected}\", but got \"{actual}\"");
        }

        // Perform verifications
        Verify("Chart Title", ExpectedChartTitle, actualChartTitle);
        Verify("Series Name", ExpectedSeriesName, actualSeriesName);
        Verify("Legend Increase", ExpectedLegendIncrease, actualLegendIncrease);
        Verify("Legend Decrease", ExpectedLegendDecrease, actualLegendDecrease);
        Verify("Legend Total", ExpectedLegendTotal, actualLegendTotal);
        Verify("Other Name", ExpectedOther, actualOther);

        // Optionally assign the default English titles to the chart to demonstrate they appear
        chart.Title.Text = actualChartTitle;
        chart.NSeries[0].Name = actualSeriesName;
        chart.Legend.Position = LegendPositionType.Right; // just to ensure legend is visible

        // Save the workbook for visual inspection
        string outputPath = "DefaultEnglishChart.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine($"Workbook saved to \"{outputPath}\".");
    }
}
