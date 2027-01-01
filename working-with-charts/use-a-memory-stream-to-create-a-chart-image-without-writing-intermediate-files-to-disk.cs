using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;      // Needed for ImageType enum
using Aspose.Cells.Rendering;

namespace ChartImageToMemoryStream
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add sample data for the chart
                // ------------------------------------------------------------
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    // Header
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");

                    // Sample rows
                    sheet.Cells["A2"].PutValue("A");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("B");
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["A4"].PutValue("C");
                    sheet.Cells["B4"].PutValue(30);

                    // ------------------------------------------------------------
                    // 2. Add a chart to the worksheet
                    // ------------------------------------------------------------
                    // Add a column chart positioned from row 6, column 0 to row 20, column 8
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                    Chart chart = sheet.Charts[chartIndex];

                    // Set the data source for the chart
                    chart.NSeries.Add("B2:B4", true);          // Values
                    chart.NSeries.CategoryData = "A2:A4";      // Categories
                    chart.Title.Text = "Sample Column Chart";

                    // ------------------------------------------------------------
                    // 3. Prepare rendering options to output an image to a stream
                    // ------------------------------------------------------------
                    ImageOrPrintOptions options = new ImageOrPrintOptions
                    {
                        ImageType = ImageType.Png,   // Desired image format
                        OnePagePerSheet = true       // Render each sheet as a separate page
                    };

                    // Render the workbook (first page = first worksheet with the chart)
                    WorkbookRender renderer = new WorkbookRender(workbook, options);

                    // ------------------------------------------------------------
                    // 4. Render the chart image into a MemoryStream (no disk I/O)
                    // ------------------------------------------------------------
                    using (MemoryStream imageStream = new MemoryStream())
                    {
                        // Render page 0 (the first worksheet) into the stream
                        renderer.ToImage(0, imageStream);

                        // Optional: write the image to a file for verification
                        File.WriteAllBytes("ChartImage.png", imageStream.ToArray());

                        Console.WriteLine($"Chart image rendered to memory. Stream length: {imageStream.Length} bytes.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}