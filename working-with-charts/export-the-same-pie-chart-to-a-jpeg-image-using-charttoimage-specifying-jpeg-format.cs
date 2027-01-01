// Title: How to export an Excel pie chart to a JPEG file using Aspose.Cells Chart.ToImage in C#
// Common Searches: C# Aspose.Cells export pie chart as JPEG image | Using Chart.ToImage to save an Excel chart as JPEG in .NET | Aspose.Cells generate JPEG from a pie chart programmatically | Save worksheet chart to JPEG with Aspose.Cells C# example | Convert Excel pie chart to JPEG using Aspose.Cells Chart.ToImage
// Tags: Aspose.Cells chart to JPEG conversion | C# generate JPEG from Excel pie chart | Chart.ToImage method JPEG output | Aspose.Cells image export for charts | Excel pie chart JPEG generation C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ExportPieChartToJpeg
{
    // The sample creates a workbook, adds fruit data, builds a pie chart, and then calls Chart.ToImage with ImageType.Jpeg to export the chart as a JPEG file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pie chart
                //    Column A – Category names
                //    Column B – Values
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(30);

                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(20);

                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(50);

                // 3. Add a pie chart to the worksheet
                //    The chart will be placed from row 6, column 0 to row 20, column 7
                int chartIndex = sheet.Charts.Add(ChartType.Pie, 5, 0, 20, 7);
                Chart pieChart = sheet.Charts[chartIndex];

                // 4. Set the data range for the chart
                //    Category labels are in A2:A4, values are in B2:B4
                pieChart.NSeries.Add("B2:B4", true);
                pieChart.NSeries.CategoryData = "A2:A4";

                // Optional: give the chart a title
                pieChart.Title.Text = "Fruit Sales Distribution";

                // 5. Export the chart to a JPEG image using Chart.ToImage specifying JPEG format
                string outputImagePath = "PieChartOutput.jpg";
                pieChart.ToImage(outputImagePath, ImageType.Jpeg);

                Console.WriteLine($"Pie chart successfully exported to JPEG file: {outputImagePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the pie chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
