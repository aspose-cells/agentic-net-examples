// Title: Localize an Aspose.Cells chart to German using SettableChartGlobalizationSettings in C#
// Common Searches: c# how to set German axis titles on an Aspose.Cells chart | using SettableChartGlobalizationSettings to translate chart legends to German in Aspose.Cells | example of localizing Aspose.Cells column chart labels to German | apply custom chart globalization settings for German language in Aspose.Cells .NET | Aspose.Cells chart localization German axis and legend
// Tags: settablechartglobalizationsettings german localization | aspocells chart axis title german | c# aspocells chart legend localization | aspocells apply chart globalization settings | c# excel chart localization with aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartLocalization
{
    // The sample creates a workbook, adds sample data and a column chart, configures a SettableChartGlobalizationSettings object with German strings for axis titles, chart title, and legend entries, applies these values to the chart's ValueAxis, CategoryAxis, and Title, and saves the result as GermanLocalizedChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Kategorie");
                sheet.Cells["A2"].PutValue("Januar");
                sheet.Cells["A3"].PutValue("Februar");
                sheet.Cells["A4"].PutValue("März");

                sheet.Cells["B1"].PutValue("Umsatz");
                sheet.Cells["B2"].PutValue(12000);
                sheet.Cells["B3"].PutValue(15000);
                sheet.Cells["B4"].PutValue(18000);

                // 3. Add a column chart that uses the data above
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 4. Create a SettableChartGlobalizationSettings instance with German strings
                SettableChartGlobalizationSettings germanSettings = new SettableChartGlobalizationSettings();
                germanSettings.SetAxisTitleName("Umsatz (EUR)");
                germanSettings.SetChartTitleName("Monatlicher Umsatz");
                germanSettings.SetLegendIncreaseName("Zunahme");
                germanSettings.SetLegendDecreaseName("Abnahme");
                germanSettings.SetLegendTotalName("Gesamt");
                germanSettings.SetOtherName("Andere");
                germanSettings.SetAxisUnitName(DisplayUnitType.Thousands, "Tausend");

                // 5. Apply the localized titles directly to the chart
                chart.ValueAxis.Title.Text = germanSettings.GetAxisTitleName();
                chart.CategoryAxis.Title.Text = "Monat";
                chart.Title.Text = germanSettings.GetChartTitleName();

                // 6. Save the workbook
                string outputPath = "GermanLocalizedChart.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
