// Title: Add a 30‑point semi‑transparent centered text watermark to every page of a PDF generated from Excel using Aspose.Cells for C#
// Common Searches: how to add a semi transparent text watermark to a PDF with Aspose.Cells C# | Aspose.Cells C# set watermark opacity when saving workbook as PDF | centered 30 point font watermark on all PDF pages using Aspose.Cells | C# Aspose.Cells PDFSaveOptions watermark configuration example | apply CONFIDENTIAL watermark to each page of PDF generated from Excel in C#
// Tags: Aspose.Cells PDF watermark configuration | RenderingWatermark opacity setting | 30pt Arial watermark Aspose.Cells | PDFSaveOptions watermark property | center-aligned watermark Aspose.Cells PDF

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsWatermarkDemo
{
    // The sample loads an Excel workbook, creates a 30‑point Arial RenderingFont, defines a RenderingWatermark with the text "CONFIDENTIAL", 40% opacity, centered alignment, and assigns it to PdfSaveOptions before saving the workbook as a PDF, resulting in the watermark appearing on every page.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Ensure the input workbook exists; if not, create a simple sample workbook
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                CreateSampleWorkbook(inputPath);
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Add some content to demonstrate the watermark effect (optional)
                sheet.Cells["A1"].PutValue("Demo of PDF watermark using Aspose.Cells");
                sheet.Cells["A3"].PutValue(DateTime.Now.ToString("F"));

                // Create a rendering font for the watermark (30‑point size)
                RenderingFont watermarkFont = new RenderingFont("Arial", 30f)
                {
                    Bold = true,
                    Color = Color.DarkGray,
                    Italic = false
                };

                // Create a text watermark
                RenderingWatermark watermark = new RenderingWatermark("CONFIDENTIAL", watermarkFont)
                {
                    // Center the watermark on each page
                    HAlignment = TextAlignmentType.Center,
                    VAlignment = TextAlignmentType.Center,
                    // 40% opacity (0.4)
                    Opacity = 0.4f,
                    // No rotation; you can set Rotation = 45 if desired
                    Rotation = 0,
                    // Place the watermark in front of the page content
                    IsBackground = false,
                    // Scale to 50% of the page size (optional)
                    ScaleToPagePercent = 50
                };

                // Configure PDF save options and assign the watermark
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Watermark = watermark,
                    // Ensure each worksheet is saved on a separate page (optional)
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF with the watermark applied to all pages
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully with watermark at \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Sample";

            // Header
            ws.Cells["A1"].PutValue("ID");
            ws.Cells["B1"].PutValue("Name");
            ws.Cells["C1"].PutValue("Quantity");

            // Sample rows
            ws.Cells["A2"].PutValue(1);
            ws.Cells["B2"].PutValue("Apples");
            ws.Cells["C2"].PutValue(150);

            ws.Cells["A3"].PutValue(2);
            ws.Cells["B3"].PutValue("Oranges");
            ws.Cells["C3"].PutValue(200);

            ws.Cells["A4"].PutValue(3);
            ws.Cells["B4"].PutValue("Bananas");
            ws.Cells["C4"].PutValue(120);

            // Apply a simple style to the header
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightBlue;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange("A1:C1").ApplyStyle(headerStyle, new StyleFlag { Font = true, CellShading = true });

            // Save the sample workbook
            wb.Save(filePath);
            Console.WriteLine($"Sample workbook created at \"{filePath}\".");
        }
    }
}
