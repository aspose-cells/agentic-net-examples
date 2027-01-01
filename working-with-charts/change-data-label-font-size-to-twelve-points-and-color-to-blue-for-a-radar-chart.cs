// Title: Format radar chart data label font size to 12 pt and color to blue using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set radar chart data label font size to 12 points | How to change radar chart data label color to blue with Aspose.Cells | Apply font styling to each point label in a radar chart using Aspose.Cells .NET | Aspose.Cells example for formatting radar chart data labels | Set data label font properties for radar chart series in C#
// Tags: radar chart label font formatting Aspose.Cells | set data label color blue .NET | customize radar chart data label size C# | apply font settings to chart points Aspose.Cells | Aspose.Cells radar chart data label styling

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RadarChartDataLabelFormatting
{
    // The example creates a workbook, populates sample data, adds a radar chart, enables data labels, and then sets the data label font to 12 pt blue for both series‑level and individual point labels before saving the file as RadarChartWithFormattedDataLabels.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the radar chart
                // Category labels in column A
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Speed");
                sheet.Cells["A3"].PutValue("Reliability");
                sheet.Cells["A4"].PutValue("Comfort");
                sheet.Cells["A5"].PutValue("Safety");
                sheet.Cells["A6"].PutValue("Efficiency");

                // Series 1 values in column B
                sheet.Cells["B1"].PutValue("Model X");
                sheet.Cells["B2"].PutValue(80);
                sheet.Cells["B3"].PutValue(70);
                sheet.Cells["B4"].PutValue(90);
                sheet.Cells["B5"].PutValue(85);
                sheet.Cells["B6"].PutValue(75);

                // Series 2 values in column C
                sheet.Cells["C1"].PutValue("Model Y");
                sheet.Cells["C2"].PutValue(75);
                sheet.Cells["C3"].PutValue(80);
                sheet.Cells["C4"].PutValue(85);
                sheet.Cells["C5"].PutValue(80);
                sheet.Cells["C6"].PutValue(70);

                // Add a radar chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Radar, 8, 0, 25, 10);
                Chart radarChart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                // Series data (values) are in B2:B6 and C2:C6, categories are in A2:A6
                radarChart.NSeries.Add("B2:B6", true);
                radarChart.NSeries[0].Name = "Model X";

                radarChart.NSeries.Add("C2:C6", true);
                radarChart.NSeries[1].Name = "Model Y";

                // Set common category data for all series
                radarChart.NSeries.CategoryData = "A2:A6";

                // Enable data labels for each series
                foreach (Series series in radarChart.NSeries)
                {
                    series.DataLabels.ShowValue = true;
                }

                // Apply font formatting (size 12 pt, blue color) to all data labels
                const int startIndex = 0;
                const int length = 100; // Large enough to cover the whole label text

                foreach (Series series in radarChart.NSeries)
                {
                    // Series‑level data labels
                    FontSetting seriesLabelFont = series.DataLabels.Characters(startIndex, length);
                    seriesLabelFont.Font.Size = 12;
                    seriesLabelFont.Font.Color = Color.Blue;

                    // Individual point data labels (ensures overrides are also formatted)
                    foreach (ChartPoint point in series.Points)
                    {
                        FontSetting pointLabelFont = point.DataLabels.Characters(startIndex, length);
                        pointLabelFont.Font.Size = 12;
                        pointLabelFont.Font.Color = Color.Blue;
                    }
                }

                // Save the workbook
                string outputPath = "RadarChartWithFormattedDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
