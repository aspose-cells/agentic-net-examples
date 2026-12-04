// Title: Convert a Column Chart to an Area Chart while Keeping Data Label Settings using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# change chart type from column to area preserving data labels | how to keep data label formatting when switching Excel chart type with Aspose.Cells | C# code to convert Excel column chart to area chart and retain label positions | sample program to change Excel chart type to area using Aspose.Cells .NET | Aspose.Cells modify existing chart type without losing data label configuration
// Tags: change Excel chart type with Aspose.Cells | retain series data label configuration | convert column chart to area chart .NET | Aspose.Cells chart manipulation C# | preserve data label positions during chart type change

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChangeChartTypeDemo
{
    // Helper class to store data‑label settings for a series
    // The example loads an Excel workbook, saves each series' DataLabels settings, switches the first chart from Column to Area, reapplies the saved label configurations, and writes the updated workbook back to disk.
    internal class DataLabelSettings
    {
        public bool ShowValue { get; set; }
        public bool ShowCategoryName { get; set; }
        public bool ShowSeriesName { get; set; }
        public bool ShowPercentage { get; set; }
        public bool ShowBubbleSize { get; set; }
        public bool ShowLegendKey { get; set; }
        public LabelPositionType Position { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a simple workbook with a column chart
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                }

                // Load the workbook that contains the chart
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Verify that at least one chart exists
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the first worksheet.");
                    return;
                }

                // Get the first chart (assumed to be a column chart)
                Chart chart = worksheet.Charts[0];

                // Preserve data‑label settings for each series
                List<DataLabelSettings> labelSettings = new List<DataLabelSettings>();
                foreach (Series series in chart.NSeries)
                {
                    DataLabels dl = series.DataLabels;
                    labelSettings.Add(new DataLabelSettings
                    {
                        ShowValue = dl.ShowValue,
                        ShowCategoryName = dl.ShowCategoryName,
                        ShowSeriesName = dl.ShowSeriesName,
                        ShowPercentage = dl.ShowPercentage,
                        ShowBubbleSize = dl.ShowBubbleSize,
                        ShowLegendKey = dl.ShowLegendKey,
                        Position = dl.Position
                    });
                }

                // Change the chart type from Column to Area
                chart.Type = ChartType.Area;

                // Re‑apply the preserved data‑label settings
                for (int i = 0; i < chart.NSeries.Count && i < labelSettings.Count; i++)
                {
                    DataLabels dl = chart.NSeries[i].DataLabels;
                    DataLabelSettings s = labelSettings[i];

                    dl.ShowValue = s.ShowValue;
                    dl.ShowCategoryName = s.ShowCategoryName;
                    dl.ShowSeriesName = s.ShowSeriesName;
                    dl.ShowPercentage = s.ShowPercentage;
                    dl.ShowBubbleSize = s.ShowBubbleSize;
                    dl.ShowLegendKey = s.ShowLegendKey;
                    dl.Position = s.Position;
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Chart type changed to Area and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        // Creates a simple workbook with sample data and a column chart
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Sample data
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("A");
                ws.Cells["A3"].PutValue("B");
                ws.Cells["A4"].PutValue("C");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["B3"].PutValue(20);
                ws.Cells["B4"].PutValue(30);

                // Add a column chart
                int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 15);
                Chart chart = ws.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Enable data labels for demonstration
                chart.NSeries[0].DataLabels.ShowValue = true;
                chart.NSeries[0].DataLabels.Position = LabelPositionType.Right;

                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
