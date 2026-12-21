// Title: Resize an Excel chart to 400 × 300 points with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart width to 400 points | How to change Excel chart height to 300 points using Aspose.Cells .NET | Programmatically resize column chart dimensions in Aspose.Cells workbook | Adjust ChartObject size in C# Aspose.Cells example | Set chart position and size in generated Excel file with Aspose.Cells
// Tags: Aspose.Cells chartobject width height | C# resize Excel chart points | Aspose.Cells set chart dimensions | column chart size adjustment Aspose | Excel chart positioning Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartResizeDemo
{
    // The example creates a workbook, adds sample data, inserts a column chart, and resizes it by assigning ChartObject.Width = 400 and ChartObject.Height = 300 points. It also demonstrates setting the chart's X and Y position before saving the file as ResizedChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Resize the chart using the ChartObject property
                // Width and Height are measured in points
                chart.ChartObject.Width = 400;   // 400 points
                chart.ChartObject.Height = 300;  // 300 points

                // Optionally, set the position of the chart
                chart.ChartObject.X = 50;   // 50 points from the left of the worksheet
                chart.ChartObject.Y = 50;   // 50 points from the top of the worksheet

                // Save the workbook to a file
                string outputPath = "ResizedChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Chart resized and workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while resizing the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
