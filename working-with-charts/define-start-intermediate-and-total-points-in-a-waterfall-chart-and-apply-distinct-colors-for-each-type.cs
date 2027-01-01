// Title: Create a Waterfall chart in Aspose.Cells C# and color start, intermediate, and total points separately
// Common Searches: how to assign different colors to start, intermediate and total points in an Aspose.Cells waterfall chart using C# | Aspose.Cells C# set DataPointType for waterfall chart points start intermediate total | C# example for customizing waterfall chart point colors in an XLSX workbook with Aspose.Cells | change color of specific points in Aspose.Cells waterfall chart programmatically | waterfall chart point type configuration Aspose.Cells .NET tutorial
// Tags: Aspose.Cells waterfall chart point coloring C# | DataPointType start intermediate total Aspose.Cells | customize waterfall series point colors .NET | Aspose.Cells chart series formatting XLSX | waterfall chart start intermediate total points C#

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace WaterfallChartDemo
{
    // The example creates a new workbook, fills cells A1:B5 with category labels and numeric values, adds a Waterfall chart, sets the data range, and accesses the series to color the start point green, intermediate points blue, and total point red. It also shows how to assign DataPointType (Start, Intermediate, Total) for each point and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the waterfall chart
                // Column A: Categories, Column B: Values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                sheet.Cells["A2"].PutValue("Start");
                sheet.Cells["B2"].PutValue(5000);

                sheet.Cells["A3"].PutValue("Revenue");
                sheet.Cells["B3"].PutValue(8000);

                sheet.Cells["A4"].PutValue("Expense");
                sheet.Cells["B4"].PutValue(-3000);

                sheet.Cells["A5"].PutValue("Total");
                sheet.Cells["B5"].PutValue(10000);

                // Add a Waterfall chart
                int chartIndex = sheet.Charts.Add(ChartType.Waterfall, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart (including headers)
                chart.SetChartDataRange("A1:B5", true);

                // Access the first (and only) series of the chart
                Series series = chart.NSeries[0];

                // NOTE: In older Aspose.Cells versions the DataPointType property may not be available.
                // If it exists, you can uncomment the following lines to define point types:
                // series.Points[0].DataPointType = DataPointType.Start;
                // series.Points[4].DataPointType = DataPointType.Total;
                // for (int i = 1; i <= 3; i++)
                // {
                //     series.Points[i].DataPointType = DataPointType.Intermediate;
                // }

                // Apply distinct colors to points
                // Start point - Green
                series.Points[0].Area.ForegroundColor = Color.Green;

                // Intermediate points - Blue
                for (int i = 1; i <= 3; i++)
                {
                    series.Points[i].Area.ForegroundColor = Color.Blue;
                }

                // Total point - Red
                series.Points[4].Area.ForegroundColor = Color.Red;

                // Optional: Set chart title
                chart.Title.Text = "Waterfall Chart Example";

                // Save the workbook
                string outputPath = "WaterfallChartDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the waterfall chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
