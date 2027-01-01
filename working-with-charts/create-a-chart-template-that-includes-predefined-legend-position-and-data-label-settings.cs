// Title: Generate an Excel chart template with right‑aligned legend and centered data labels using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set chart legend to right side without overlay | Add centered data labels to a column chart using Aspose.Cells | Create an Excel chart template with predefined legend position in .NET | Save a chart as a reusable template file with Aspose.Cells | Configure series data label font and position in Aspose.Cells chart | Example of quarterly sales column chart template with Aspose.Cells
// Tags: Aspose.Cells set chart legend position | Aspose.Cells configure data labels | Aspose.Cells column chart template creation | Aspose.Cells save workbook as xlsx template | Aspose.Cells chart object sizing and placement | Aspose.Cells series data label formatting

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartTemplateDemo
{
    // The sample creates a new workbook, adds quarterly sales data, inserts a column chart, positions the legend on the right without overlay, applies centered data labels showing values and category names for both series, adjusts chart size and placement, and saves the file as an Excel template (XLSX) using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                // Categories
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Series 1 values
                sheet.Cells["B1"].PutValue("Sales 2022");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // Series 2 values
                sheet.Cells["C1"].PutValue("Sales 2023");
                sheet.Cells["C2"].PutValue(130);
                sheet.Cells["C3"].PutValue(160);
                sheet.Cells["C4"].PutValue(190);
                sheet.Cells["C5"].PutValue(210);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                int seriesIndex1 = chart.NSeries.Add("B2:B5", true); // 2022 series
                int seriesIndex2 = chart.NSeries.Add("C2:C5", true); // 2023 series

                // Set category (X) axis data
                chart.NSeries.CategoryData = "A2:A5";

                // Set chart title
                chart.Title.Text = "Quarterly Sales Comparison";

                // Predefined legend position (right side, not overlaying)
                chart.Legend.Position = LegendPositionType.Right;
                chart.Legend.IsOverLay = false;

                // Data label settings for the first series
                Series series1 = chart.NSeries[seriesIndex1];
                series1.DataLabels.ShowValue = true;
                series1.DataLabels.ShowCategoryName = true;
                series1.DataLabels.Position = LabelPositionType.Center;
                series1.DataLabels.Font.Color = Color.Black;
                series1.DataLabels.Font.Size = 10;

                // Data label settings for the second series
                Series series2 = chart.NSeries[seriesIndex2];
                series2.DataLabels.ShowValue = true;
                series2.DataLabels.ShowCategoryName = true;
                series2.DataLabels.Position = LabelPositionType.Center;
                series2.DataLabels.Font.Color = Color.Black;
                series2.DataLabels.Font.Size = 10;

                // Adjust chart size and placement
                chart.ChartObject.X = 50;   // pixels from left
                chart.ChartObject.Y = 50;   // pixels from top
                chart.ChartObject.Width = 600;
                chart.ChartObject.Height = 400;

                // Save the workbook as a template
                string outputPath = "ChartTemplate.xlsx";

                // Ensure the directory exists before saving
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Chart template saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart template:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
