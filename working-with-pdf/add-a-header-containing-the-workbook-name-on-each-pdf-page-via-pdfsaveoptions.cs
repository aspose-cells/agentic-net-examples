using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AddWorkbookHeaderToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file path (change as needed)
            string inputPath = "input.xlsx";
            // Output PDF file path
            string outputPath = "output.pdf";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Determine the workbook name to use in the header (file name without extension)
                string workbookName = Path.GetFileNameWithoutExtension(inputPath);

                // Apply the header to every worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Set the center header (section 1) to the workbook name
                    // You can also use SetHeader(0, ...) for left or SetHeader(2, ...) for right
                    sheet.PageSetup.SetHeader(1, $"&\"Arial,Bold\"&12 {workbookName}");
                }

                // Configure PDF save options (optional customizations)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: one PDF page per worksheet
                    OnePagePerSheet = false,
                    // Example: compliance level (PdfCompliance.PdfA1b, PdfCompliance.PdfA1a, etc.)
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF with the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to \"{outputPath}\" with workbook name header on each page.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}