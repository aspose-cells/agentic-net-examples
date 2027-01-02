using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartCaption
{
    class Program
    {
        static void Main(string[] args)
        {
            // Output image path
            const string finalImagePath = "chart_with_caption.png";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with sample data and a chart
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data (A1:B5)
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

                // Add a column chart covering the data range
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.SetChartDataRange("A1:B5", true);
                chart.Title.Text = "Sample Column Chart";

                // -----------------------------------------------------------------
                // 2. Add a caption label below the chart using Aspose.Cells drawing API
                // -----------------------------------------------------------------
                // The coordinates are in 1/4000 of the chart area.
                // Position the label at the bottom of the chart (top = 4000, left = 0)
                Label captionLabel = chart.Shapes.AddLabelInChart(4000, 0, 800, 2000);
                captionLabel.Text = "Figure 1: Sample Column Chart";
                captionLabel.Font.Color = System.Drawing.Color.Black;
                captionLabel.Font.Size = 14;
                captionLabel.Font.IsBold = true;

                // -----------------------------------------------------------------
                // 3. Render the worksheet (which now contains the chart with caption) to a PNG image
                // -----------------------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    OnePagePerSheet = true
                };

                SheetRender sheetRender = new SheetRender(sheet, renderOptions);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(finalImagePath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Render the first page directly to a file
                sheetRender.ToImage(0, finalImagePath);

                Console.WriteLine($"Final image with caption saved to: {Path.GetFullPath(finalImagePath)}");
            }
            catch (Exception ex)
            {
                // Output full error details for troubleshooting
                Console.Error.WriteLine("An error occurred while processing the chart image:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }
    }
}