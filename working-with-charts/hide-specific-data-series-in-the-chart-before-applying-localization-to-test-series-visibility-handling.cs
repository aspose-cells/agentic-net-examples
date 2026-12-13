// Title: Hide a data series in an Aspose.Cells column chart and then apply French localization using C#
// Common Searches: Aspose.Cells hide second series in column chart C# before setting workbook culture | set IsFiltered property on a chart series with Aspose.Cells in C# | apply French CultureInfo to an Aspose.Cells workbook and localize chart title | filter chart series in Aspose.Cells so it stays hidden after localization | C# example for hiding a chart series then localizing an Excel file with Aspose.Cells
// Tags: hide chart series Aspose.Cells C# | set IsFiltered Aspose.Cells chart | apply CultureInfo Aspose.Cells workbook | localize chart title Aspose.Cells French | column chart series visibility Aspose.Cells

using System;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideSeriesAndLocalizeChart
{
    // The example creates a workbook, adds sample data for two series, builds a column chart, hides the second series by setting its IsFiltered property to true, applies a French (fr-FR) CultureInfo to the workbook to localize the chart, sets a localized chart title, and saves the file as HiddenSeriesLocalizedChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for two series
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["C1"].PutValue("Series 2");

                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                sheet.Cells["C2"].PutValue(80);
                sheet.Cells["C3"].PutValue(110);
                sheet.Cells["C4"].PutValue(130);
                sheet.Cells["C5"].PutValue(170);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Add the two data series to the chart
                int series1Idx = chart.NSeries.Add("B2:B5", true);
                chart.NSeries[series1Idx].Name = "Series 1";

                int series2Idx = chart.NSeries.Add("C2:C5", true);
                chart.NSeries[series2Idx].Name = "Series 2";

                // 5. Hide the second series before applying localization
                chart.NSeries[series2Idx].IsFiltered = true;
                Console.WriteLine($"Series \"{chart.NSeries[series2Idx].Name}\" IsFiltered = {chart.NSeries[series2Idx].IsFiltered}");

                // 6. Apply localization settings to the workbook (affects the chart)
                workbook.Settings.CultureInfo = new CultureInfo("fr-FR");

                // 7. Set a localized title to demonstrate the effect
                chart.Title.Text = "Analyse des ventes (Q1‑Q4)";
                chart.Title.IsVisible = true;

                // 8. Save the workbook
                string outputPath = "HiddenSeriesLocalizedChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
