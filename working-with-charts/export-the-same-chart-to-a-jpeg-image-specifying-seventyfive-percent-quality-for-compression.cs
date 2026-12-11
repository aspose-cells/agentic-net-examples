// Title: Export an Aspose.Cells column chart to a JPEG file with 75 % quality using C#
// Common Searches: C# Aspose.Cells export chart as JPEG with custom quality setting | How to set JPEG compression level when saving a chart image in Aspose.Cells | Aspose.Cells ImageOrPrintOptions Quality property example for chart export | Export column chart to JPEG with 75% quality using Aspose.Cells C# | Saving Aspose.Cells chart to JPEG with specific compression ratio
// Tags: aspocells chart jpeg export | imageorprintoptions quality property c# | jpeg compression level aspocells chart | export column chart as jpeg aspocells | chart image quality setting aspocells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace ExportChartToJpeg
{
    // The sample creates a workbook, adds sample data, builds a column chart, configures ImageOrPrintOptions to use JPEG format with 75% quality, and exports the chart to a JPEG file named ChartOutput.jpg.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting JPEG image will be saved
            string outputImagePath = Path.Combine(Directory.GetCurrentDirectory(), "ChartOutput.jpg");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["A3"].PutValue("Orange");
                worksheet.Cells["A4"].PutValue("Banana");

                worksheet.Cells["B1"].PutValue("Sales");
                worksheet.Cells["B2"].PutValue(1200);
                worksheet.Cells["B3"].PutValue(800);
                worksheet.Cells["B4"].PutValue(1500);

                // 3. Add a column chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // 4. Set the data range for the chart
                chart.SetChartDataRange("A1:B4", true);

                // 5. Configure image export options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg, // Specify JPEG format
                    Quality = 75                 // Set JPEG quality to 75%
                };

                // 6. Export the chart to a JPEG file with the specified quality
                chart.ToImage(outputImagePath, imgOptions);

                Console.WriteLine($"Chart successfully exported to JPEG with 75% quality at:");
                Console.WriteLine(outputImagePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
