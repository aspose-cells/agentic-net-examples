using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Prepare a workbook – either load an existing file or create one.
            // -----------------------------------------------------------------
            string inputPath = "input.xlsx";
            Workbook workbook;

            if (File.Exists(inputPath))
            {
                // Load existing workbook
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from '{inputPath}'.");
            }
            else
            {
                // Create a new workbook with sample data and a chart
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sample";

                // Populate some data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(30);

                // Add a simple column chart
                int chartIdx = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = sheet.Charts[chartIdx];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Save the generated workbook for reference (optional)
                string generatedPath = "generated_input.xlsx";
                workbook.Save(generatedPath);
                Console.WriteLine($"Created a sample workbook '{generatedPath}'.");
            }

            // -----------------------------------------------------------------
            // 2. Configure PDF save options.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: keep one page per sheet for easier verification.
                OnePagePerSheet = true
                // Note: ImageResolution property is not available in this version.
                // DPI for images can be controlled via ImageOrPrintOptions when rendering charts/images.
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook as PDF.
            // -----------------------------------------------------------------
            string outputPdf = "output_300dpi.pdf";
            workbook.Save(outputPdf, pdfOptions);
            Console.WriteLine($"Workbook successfully saved to PDF: '{outputPdf}'.");

            // -----------------------------------------------------------------
            // 4. Verify that the PDF file exists and report its size.
            // -----------------------------------------------------------------
            if (File.Exists(outputPdf))
            {
                long fileSize = new FileInfo(outputPdf).Length;
                Console.WriteLine($"PDF file size: {fileSize / 1024} KB");
            }
            else
            {
                Console.WriteLine("Error: PDF file was not created.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}