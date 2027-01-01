using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartCaption
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "chart_with_caption.png";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                }

                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one chart; if not, create a simple column chart
                if (sheet.Charts.Count == 0)
                {
                    // Populate sample data
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["A2"].PutValue("A");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("B");
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["A4"].PutValue("C");
                    sheet.Cells["B4"].PutValue(30);

                    // Add chart
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 1, 20, 10);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.SetChartDataRange("A1:B4", true);
                }

                // Get the first chart
                Chart firstChart = sheet.Charts[0];

                // Add a caption as a label inside the chart (positioned below the plot area)
                string captionText = "Sample Chart Caption";
                // The coordinates are in 1/4000 of the chart area; values may be adjusted as needed
                var label = firstChart.Shapes.AddLabelInChart(3500, 0, 500, 4000);
                label.Text = captionText;

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Render the first page (the chart) to a PNG file
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions(); // format inferred from file extension
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                sheetRender.ToImage(0, outputPath);

                Console.WriteLine($"Chart image with caption saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}