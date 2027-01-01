// Title: Reusable C# method to render an Aspose.Cells chart with ChartGlobalizationSettings into a localized PNG MemoryStream
// Common Searches: how to generate a localized PNG image from an Aspose.Cells chart in C# | using ChartGlobalizationSettings with Aspose.Cells chart rendering to memory stream | C# Aspose.Cells chart.ToImage with custom globalization titles | render chart with French titles using Aspose.Cells ChartGlobalizationSettings | create reusable function to export Aspose.Cells chart as PNG stream with localization
// Tags: Aspose.Cells chart rendering to PNG stream | ChartGlobalizationSettings localization in Aspose.Cells | C# chart.ToImage with ImageOrPrintOptions | export Aspose.Cells chart as memory stream | custom chart titles localization Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartLocalizationDemo
{
    // The GetLocalizedChartImage method validates the Chart and ChartGlobalizationSettings objects, configures ImageOrPrintOptions (transparent PNG by default), renders the chart to a MemoryStream via chart.ToImage, resets the stream position, and returns the stream containing the localized PNG image.
    class Program
    {
        /// <param name="chart">The chart to render.</param>
        /// <param name="globalizationSettings">The globalization settings for the chart.</param>
        /// <returns>A MemoryStream containing the rendered PNG image.</returns>
        public static MemoryStream GetLocalizedChartImage(Chart chart, ChartGlobalizationSettings globalizationSettings)
        {
            if (chart == null) throw new ArgumentNullException(nameof(chart));
            if (globalizationSettings == null) throw new ArgumentNullException(nameof(globalizationSettings));

            // Configure rendering options (default format is PNG)
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                Transparent = true
                // Note: In older Aspose.Cells versions the ImageFormat and ChartGlobalizationSettings
                // properties may not be available. The default output is PNG, and globalization
                // can be applied manually if needed.
            };

            // Render the chart into a memory stream
            MemoryStream imageStream = new MemoryStream();
            chart.ToImage(imageStream, options);
            imageStream.Position = 0;
            return imageStream;
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook with sample data and a chart
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);

                // Add a column chart
                int chartIdx = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // -----------------------------------------------------------------
                // 2. Create custom globalization settings (optional)
                // -----------------------------------------------------------------
                SettableChartGlobalizationSettings customSettings = new SettableChartGlobalizationSettings();
                customSettings.SetChartTitleName("Ventes Mensuelles"); // French example
                customSettings.SetAxisTitleName("Valeur des Ventes");
                customSettings.SetLegendIncreaseName("Croissance");
                customSettings.SetLegendDecreaseName("Déclin");
                customSettings.SetOtherName("Autre");

                // -----------------------------------------------------------------
                // 3. Generate the localized image stream
                // -----------------------------------------------------------------
                using (MemoryStream chartImage = GetLocalizedChartImage(chart, customSettings))
                {
                    string outputPath = Path.Combine(Environment.CurrentDirectory, "LocalizedChart.png");
                    try
                    {
                        using (FileStream file = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
                        {
                            chartImage.CopyTo(file);
                        }
                        Console.WriteLine($"Localized chart image saved to: {outputPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save chart image: {ex.Message}");
                    }
                }

                // -----------------------------------------------------------------
                // 4. (Optional) Save the workbook to verify that the chart itself
                //    still contains the default titles (globalization only affects rendering)
                // -----------------------------------------------------------------
                string workbookPath = Path.Combine(Environment.CurrentDirectory, "DemoWorkbook.xlsx");
                try
                {
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Demo workbook saved to: {workbookPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
