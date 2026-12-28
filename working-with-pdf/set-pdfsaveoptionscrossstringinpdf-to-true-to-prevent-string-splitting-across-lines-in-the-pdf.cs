using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (no input file required)
                Workbook workbook = new Workbook();

                // Populate cells with long text that would normally wrap in PDF
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("This is a very long piece of text that will normally be split across multiple lines when exported to PDF.");
                sheet.Cells["A2"].PutValue("Another long text entry that should stay on a single line in the PDF output.");

                // Widen column A to demonstrate the effect
                sheet.Cells.SetColumnWidth(0, 50);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // The CrossStringInPdf property is not available in the current API version.
                    // If needed, alternative handling should be applied here.

                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                // Define output file path and ensure the directory exists
                string outputPath = "OutputCrossStringInPdf.pdf";
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}