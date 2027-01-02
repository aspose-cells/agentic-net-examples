using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgChartExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare output directory
                string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "output");
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(25);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Fruit Sales";
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Configure image options for SVG output
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Svg,          // Export as SVG
                    OnePagePerSheet = true              // Render the whole sheet on one page (not strictly needed for chart)
                };

                // Build a timestamped filename
                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                string svgFileName = Path.Combine(outputDir, $"Chart_{timestamp}.svg");

                // Export the chart to SVG
                chart.ToImage(svgFileName, imgOptions);

                Console.WriteLine($"Chart exported successfully to: {svgFileName}");

                // Verify that the file was created and contains SVG content
                if (File.Exists(svgFileName))
                {
                    string svgContent = File.ReadAllText(svgFileName);
                    Console.WriteLine($"File size: {new FileInfo(svgFileName).Length} bytes");
                    Console.WriteLine($"SVG root element present: {svgContent.Contains("<svg")}");
                }
                else
                {
                    Console.WriteLine("Error: SVG file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}