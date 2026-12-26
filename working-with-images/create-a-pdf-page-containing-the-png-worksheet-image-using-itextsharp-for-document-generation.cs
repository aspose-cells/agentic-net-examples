using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfWithITextSharp
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths (adjust as needed)
            string excelPath = "input.xlsx";
            string pdfPath = "output.pdf";

            // Validate input Excel file existence
            if (!File.Exists(excelPath))
            {
                Console.Error.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Use the first worksheet

                // OPTIONAL: Render the worksheet to a PNG image (if you need the image separately)
                // This block can be removed if only PDF output is required.
                string pngPath = "worksheet.png";
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };
                SheetRender sheetRender = new SheetRender(worksheet, imgOptions);
                sheetRender.ToImage(0, pngPath);
                sheetRender.Dispose();

                // Verify PNG creation (optional)
                if (!File.Exists(pngPath))
                {
                    Console.Error.WriteLine($"Warning: PNG image was not created at '{pngPath}'. Continuing with PDF generation.");
                }

                // Save the workbook directly as PDF
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b // Example option; adjust as needed
                };
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}