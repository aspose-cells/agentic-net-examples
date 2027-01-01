using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // Required for ImageType enum
using Aspose.Cells.LowCode;
using PdfSaveOptions = Aspose.Cells.PdfSaveOptions; // Alias to avoid conflict with LowCode namespace

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            // Populate some data so gridlines are visible
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["C1"].PutValue("Price");

            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["C2"].PutValue(0.5);

            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(5);
            sheet.Cells["C3"].PutValue(0.3);

            // -----------------------------------------------------------------
            // 2. Ensure gridlines are visible and set a hair (thin solid) style for preview
            // -----------------------------------------------------------------
            sheet.IsGridlinesVisible = true;
            sheet.GridlineColor = Color.Black; // Better contrast

            ImageOrPrintOptions printOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,          // Use Aspose.Cells.Drawing.ImageType
                GridlineType = GridlineType.Hair,   // Thin continuous line for preview
                OnePagePerSheet = true
            };

            // Render a preview PNG (optional)
            SheetRender pngRenderer = new SheetRender(sheet, printOptions);
            string pngPath = "gridlines_preview.png";

            try
            {
                pngRenderer.ToImage(0, pngPath);
                Console.WriteLine($"Preview image saved to: {pngPath}");
            }
            catch (Exception imgEx)
            {
                Console.WriteLine("Failed to generate preview image:");
                Console.WriteLine(imgEx.Message);
            }

            // -----------------------------------------------------------------
            // 3. Save the workbook as PDF with gridlines rendered
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Compliance = PdfCompliance.PdfA1b,
                OnePagePerSheet = true
                // Gridline rendering is controlled by IsGridlinesVisible and GridlineColor
            };

            string pdfPath = "solid_gridlines_output.pdf";

            // Save the workbook as PDF
            workbook.Save(pdfPath, pdfOptions);
            Console.WriteLine($"PDF saved to: {pdfPath}");

            // -----------------------------------------------------------------
            // 4. Verify that the PDF file was created successfully
            // -----------------------------------------------------------------
            if (File.Exists(pdfPath))
            {
                FileInfo info = new FileInfo(pdfPath);
                Console.WriteLine($"Verification passed: PDF file exists ({info.Length} bytes).");
            }
            else
            {
                Console.WriteLine("Verification failed: PDF file was not created.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}