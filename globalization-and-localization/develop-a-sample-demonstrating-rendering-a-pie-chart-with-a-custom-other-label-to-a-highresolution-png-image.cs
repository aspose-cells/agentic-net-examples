// Title: Render a high‑resolution PNG of a pie chart with a custom “Other” label using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export pie chart to 300 DPI PNG | How to set a custom 'Other' category label in an Aspose.Cells pie chart | Aspose.Cells ImageOrPrintOptions configure high‑resolution PNG for charts | Render Excel chart to PNG with specific DPI using Aspose.Cells .NET | Add data labels showing percentages to a pie chart in Aspose.Cells C#
// Tags: pie chart PNG export with Aspose.Cells | custom other label chart globalization Aspose.Cells | high DPI image rendering Aspose.Cells C# | ImageOrPrintOptions PNG 300 DPI Aspose.Cells | C# Aspose.Cells chart data labels percentages

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // For ImageType enum

namespace PieChartRenderSample
{
    // The example creates a workbook, populates category and value columns, adds a pie chart linked to that data, enables data labels to display category names and percentages, shows where a custom "Other" label could be applied via globalization settings, configures ImageOrPrintOptions for PNG output at 300 DPI, and uses SheetRender to generate a high‑resolution PNG file of the worksheet containing the chart.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate data for the pie chart
                //    Column A – Category names
                //    Column B – Corresponding values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                string[] categories = { "Alpha", "Beta", "Gamma", "Delta", "Epsilon", "Zeta", "Eta", "Theta", "Iota", "Kappa" };
                double[] values = { 40, 30, 15, 5, 3, 2, 1, 1, 0.5, 0.5 };

                for (int i = 0; i < categories.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(categories[i]); // A column
                    sheet.Cells[i + 2, 1].PutValue(values[i]);    // B column
                }

                // 3. Add a pie chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 12, 0, 30, 8);
                Chart pieChart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                //   Series values: B2:B11
                //   Category labels: A2:A11
                pieChart.NSeries.Add("B2:B11", true);
                pieChart.NSeries.CategoryData = "A2:A11";

                // Enable data labels to show category names and percentages
                if (pieChart.NSeries.Count > 0)
                {
                    Series series = pieChart.NSeries[0];
                    series.DataLabels.ShowCategoryName = true;
                    series.DataLabels.ShowPercentage = true;
                }

                // 4. (Optional) Customize the "Other" label.
                // Note: The current Aspose.Cells version may not expose a direct property on Chart.
                // If needed, you can set workbook-level globalization settings instead.
                // Example (commented out because the property may not exist in this version):
                // SettableChartGlobalizationSettings globalization = new SettableChartGlobalizationSettings();
                // globalization.SetOtherName("Custom Other");
                // pieChart.GlobalizationSettings = globalization;

                // 5. Configure high‑resolution image rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 300, // 300 DPI horizontal
                    VerticalResolution = 300,   // 300 DPI vertical
                    OnePagePerSheet = true,
                    Transparent = false
                };

                // 6. Render the worksheet (which contains the chart) to a PNG file
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                string outputPath = "PieChart_CustomOther.png";
                renderer.ToImage(0, outputPath);

                Console.WriteLine($"Pie chart rendered successfully to \"{outputPath}\" with 300 DPI resolution.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating or rendering the pie chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
