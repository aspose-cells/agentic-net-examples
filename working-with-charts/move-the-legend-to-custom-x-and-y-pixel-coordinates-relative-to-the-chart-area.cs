// Title: Set a chart legend to custom X and Y coordinates in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# place chart legend at exact X Y coordinates | how to move Excel chart legend to a custom position using Aspose.Cells .NET | set legend X and Y values in an Aspose.Cells chart | disable automatic legend sizing and specify width and height in Aspose.Cells | custom legend placement for a column chart with Aspose.Cells for .NET | position chart legend relative to the chart area in Aspose.Cells
// Tags: chart legend custom position Aspose.Cells .NET | set legend X coordinate Aspose.Cells | set legend Y coordinate Aspose.Cells | disable automatic legend sizing Aspose.Cells | define legend width height Aspose.Cells | column chart legend placement Excel Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LegendPositionExample
{
    // The example creates a workbook, adds sample data, inserts a column chart, and manually positions the chart legend by assigning X and Y values (in points), setting explicit width and height, disabling automatic sizing, and then saves the workbook as an XLSX file.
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
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(12000);
                sheet.Cells["B3"].PutValue(15000);
                sheet.Cells["B4"].PutValue(18000);
                sheet.Cells["B5"].PutValue(21000);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Access the legend object
                Legend legend = chart.Legend;

                // Set custom position using X/Y (points). 
                // Note: LegendPositionType.Custom is not available in newer versions,
                // so we rely on manual X/Y positioning without changing the Position enum.
                legend.X = 50;   // horizontal offset (points)
                legend.Y = 150;  // vertical offset (points)

                // Optionally set size of the legend (also in points)
                legend.Width = 200;
                legend.Height = 100;

                // Disable automatic sizing so the custom size is respected
                legend.IsAutomaticSize = false;

                // Save the workbook
                string outputPath = "LegendCustomPosition.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'. Legend positioned at X={legend.X}, Y={legend.Y}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
