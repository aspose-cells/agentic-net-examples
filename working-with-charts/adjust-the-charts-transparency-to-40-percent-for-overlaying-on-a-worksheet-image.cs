using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ChartTransparencyOverlay
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for output images
                const string worksheetImagePath = "worksheet.png";
                const string finalImagePath = "worksheet_with_chart.png";

                // 1. Create a workbook, add data and a chart
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 2. Set chart transparency to 40%
                // Transparency: 0 = opaque, 1 = fully transparent
                chart.ChartArea.Area.FillFormat.Transparency = 0.4;
                chart.PlotArea.Area.FillFormat.Transparency = 0.4;

                // 3. Render the worksheet (which now contains the transparent chart) to an image
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    Transparent = true,               // Make worksheet background transparent
                    HorizontalResolution = 150,
                    VerticalResolution = 150
                };

                SheetRender sheetRender = new SheetRender(sheet, options);
                sheetRender.ToImage(0, worksheetImagePath);

                // 4. Since the chart is already part of the worksheet image, just copy/rename the file as the final result
                if (System.IO.File.Exists(worksheetImagePath))
                {
                    System.IO.File.Copy(worksheetImagePath, finalImagePath, true);
                }

                Console.WriteLine("Worksheet image with transparent chart saved to: " + finalImagePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}