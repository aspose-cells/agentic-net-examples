using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WatermarkTimelinePdf
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with a timeline (line) chart.
                // -----------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

                // Populate sample data.
                sourceSheet.Cells["A1"].PutValue("Date");
                sourceSheet.Cells["B1"].PutValue("Value");
                sourceSheet.Cells["A2"].PutValue(new DateTime(2023, 1, 1));
                sourceSheet.Cells["B2"].PutValue(10);
                sourceSheet.Cells["A3"].PutValue(new DateTime(2023, 2, 1));
                sourceSheet.Cells["B3"].PutValue(20);
                sourceSheet.Cells["A4"].PutValue(new DateTime(2023, 3, 1));
                sourceSheet.Cells["B4"].PutValue(15);
                sourceSheet.Cells["A5"].PutValue(new DateTime(2023, 4, 1));
                sourceSheet.Cells["B5"].PutValue(30);

                // Add a line chart.
                int chartIndex = sourceSheet.Charts.Add(ChartType.Line, 7, 0, 25, 10);
                Chart timelineChart = sourceSheet.Charts[chartIndex];
                timelineChart.NSeries.Add("B2:B5", true);
                timelineChart.NSeries.CategoryData = "A2:A5";
                timelineChart.Title.Text = "Sample Timeline";

                // -----------------------------------------------------------------
                // 2. Render the chart to an image file.
                // -----------------------------------------------------------------
                string tempImagePath = Path.Combine(Path.GetTempPath(), "timeline.png");
                // Ensure any previous file is removed.
                if (File.Exists(tempImagePath))
                {
                    File.Delete(tempImagePath);
                }

                // Save chart as PNG.
                timelineChart.ToImage(tempImagePath, ImageType.Png);
                Console.WriteLine($"Timeline image saved to: {tempImagePath}");

                // -----------------------------------------------------------------
                // 3. Create a new workbook and insert the rendered image.
                // -----------------------------------------------------------------
                Workbook finalWorkbook = new Workbook();
                Worksheet finalSheet = finalWorkbook.Worksheets[0];

                if (!File.Exists(tempImagePath))
                {
                    Console.WriteLine("Rendered image not found. Aborting.");
                    return;
                }

                int pictureIndex = finalSheet.Pictures.Add(0, 0, tempImagePath);
                Picture picture = finalSheet.Pictures[pictureIndex];
                // Set a reasonable size (points). Adjust as needed.
                picture.Width = 500;
                picture.Height = 400;

                // -----------------------------------------------------------------
                // 4. Create a text watermark.
                // -----------------------------------------------------------------
                RenderingFont watermarkFont = new RenderingFont("Arial", 48f)
                {
                    Bold = true,
                    Color = System.Drawing.Color.FromArgb(128, 255, 0, 0) // semi‑transparent red
                };

                RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
                {
                    HAlignment = TextAlignmentType.Center,
                    VAlignment = TextAlignmentType.Center,
                    Rotation = 45,
                    Opacity = 0.3f,
                    IsBackground = false
                };

                // -----------------------------------------------------------------
                // 5. Configure PDF save options with the watermark.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Watermark = watermark,
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 6. Save the final workbook as a PDF.
                // -----------------------------------------------------------------
                string outputPdfPath = "TimelineWithWatermark.pdf";
                finalWorkbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF with watermark saved to: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}