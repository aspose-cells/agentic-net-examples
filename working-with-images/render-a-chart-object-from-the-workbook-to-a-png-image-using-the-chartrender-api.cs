using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ChartRenderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output PNG image
                string outputImagePath = "RenderedChart.png";

                // -----------------------------------------------------------------
                // 1. Create a workbook and add sample data for the chart.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data (A1:B5)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);
                sheet.Cells["B5"].PutValue(200);

                // -----------------------------------------------------------------
                // 2. Add a chart to the worksheet.
                // -----------------------------------------------------------------
                // Parameters: chart type, upper-left row, upper-left column, lower-right row, lower-right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart.
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Optional: set chart title and other properties.
                chart.Title.Text = "Monthly Sales";
                chart.ShowLegend = true;

                // -----------------------------------------------------------------
                // 3. Prepare image rendering options.
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Transparent = true
                };

                // -----------------------------------------------------------------
                // 4. Render the chart to a PNG image.
                // -----------------------------------------------------------------
                try
                {
                    // Chart.ToImage saves the chart directly to a file using the specified options.
                    chart.ToImage(outputImagePath, imgOptions);
                    Console.WriteLine($"Chart successfully rendered to '{Path.GetFullPath(outputImagePath)}'.");
                }
                catch (Exception renderEx)
                {
                    Console.Error.WriteLine("Error rendering chart to image:");
                    Console.Error.WriteLine(renderEx.Message);
                }

                // -----------------------------------------------------------------
                // 5. (Optional) Save the workbook for verification.
                // -----------------------------------------------------------------
                string workbookPath = "SampleWorkbook.xlsx";
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook with the chart saved to '{Path.GetFullPath(workbookPath)}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}