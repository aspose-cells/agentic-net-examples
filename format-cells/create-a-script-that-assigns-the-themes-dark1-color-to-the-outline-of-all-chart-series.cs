// Title: Apply the theme's Dark1 color to the outline of every chart series using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set chart series border color to theme Dark1 | How to retrieve the theme Text1 color and use it for chart series outlines in Aspose.Cells | Programmatically make chart series borders visible and colored with Aspose.Cells .NET | Apply a theme-based outline color to all Excel chart series using Aspose.Cells API | Set chart series outline styling to the workbook theme with Aspose.Cells in C#
// Tags: Aspose.Cells chart series outline formatting | GetThemeColor Dark1 Aspose.Cells | Excel chart series border styling .NET | Programmatic chart series border visibility C# | Theme-based chart outline color Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AssignDark1OutlineToChartSeries
{
    // The example loads or creates an Excel workbook, ensures a chart exists, retrieves the workbook's Dark1 (Text1) theme color via GetThemeColor, and then iterates through each chart and its series to set the series border color to that theme color and enable border visibility before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "Input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "Output_Dark1Outline.xlsx";

            try
            {
                // Load the workbook (create a sample one if the file does not exist)
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                }

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one chart; add a sample column chart if none exist
                if (sheet.Charts.Count == 0)
                {
                    int chartIdx = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                    Chart sampleChart = sheet.Charts[chartIdx];
                    sampleChart.NSeries.Add("B2:B5", true);
                    sampleChart.NSeries.CategoryData = "A2:A5";
                }

                // Retrieve the theme's Dark1 color (mapped to Text1 in Aspose.Cells)
                Color dark1Color = workbook.GetThemeColor(ThemeColorType.Text1);

                // Apply the color to the outline of each series in every chart
                foreach (Chart chart in sheet.Charts)
                {
                    foreach (Series series in chart.NSeries)
                    {
                        series.Border.Color = dark1Color;
                        series.Border.IsVisible = true; // Ensure the border is drawn
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        // Creates a simple workbook with sample data and a column chart
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("Jan");
            ws.Cells["A3"].PutValue("Feb");
            ws.Cells["A4"].PutValue("Mar");
            ws.Cells["A5"].PutValue("Apr");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["B3"].PutValue(20);
            ws.Cells["B4"].PutValue(30);
            ws.Cells["B5"].PutValue(25);

            int chartIdx = ws.Charts.Add(ChartType.Column, 7, 0, 25, 12);
            Chart chart = ws.Charts[chartIdx];
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";

            return wb;
        }
    }
}
