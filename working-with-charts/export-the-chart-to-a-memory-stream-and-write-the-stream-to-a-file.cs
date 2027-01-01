// Title: Export an Aspose.Cells column chart to a PNG file via a MemoryStream in C#
// Common Searches: C# Aspose.Cells export chart to PNG without saving intermediate file | How to render an Excel chart to a memory stream using Aspose.Cells | Save Aspose.Cells chart image directly to disk from MemoryStream | Aspose.Cells chart.ToImage with ImageOrPrintOptions example in C# | Write chart image bytes from MemoryStream to file using Aspose.Cells
// Tags: Aspose.Cells chart PNG export using ImageOrPrintOptions | chart.ToImage method with MemoryStream in C# | write image bytes from MemoryStream to file .NET | render Excel column chart as PNG image | Aspose.Cells chart rendering without temporary files

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // Required for ImageType enum

namespace ExportChartToMemoryStream
{
    // The example creates a workbook, adds sample data and a column chart, then uses ImageOrPrintOptions with ImageType.Png to render the chart into a MemoryStream via chart.ToImage. After resetting the stream position, the PNG bytes are written to a file named ExportedChart.png, demonstrating a clean way to export an Aspose.Cells chart without intermediate files and with proper exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputImagePath = "ExportedChart.png";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    // 2. Populate sample data for the chart
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["A2"].PutValue("A");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("B");
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["A4"].PutValue("C");
                    sheet.Cells["B4"].PutValue(30);
                    sheet.Cells["A5"].PutValue("D");
                    sheet.Cells["B5"].PutValue(40);

                    // 3. Add a column chart to the worksheet
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 8);
                    Chart chart = sheet.Charts[chartIndex];

                    // 4. Set the data source for the chart
                    chart.NSeries.Add("B2:B5", true);
                    chart.NSeries.CategoryData = "A2:A5";

                    // Optional: give the chart a title
                    chart.Title.Text = "Sample Column Chart";

                    // 5. Export the chart to a memory stream
                    using (MemoryStream chartStream = new MemoryStream())
                    {
                        // Configure image export options
                        ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                        {
                            ImageType = ImageType.Png // Use the correct ImageType enum
                        };

                        // Render the chart into the stream
                        chart.ToImage(chartStream, imgOptions);

                        // Reset stream position before reading
                        chartStream.Position = 0;

                        // 6. Write the memory stream contents to a physical file
                        File.WriteAllBytes(outputImagePath, chartStream.ToArray());

                        Console.WriteLine($"Chart successfully exported to '{outputImagePath}'.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
