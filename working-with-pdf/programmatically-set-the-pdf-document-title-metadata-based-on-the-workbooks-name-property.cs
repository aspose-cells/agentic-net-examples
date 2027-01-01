using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfTitleFromWorkbook
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel workbook and output PDF file
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: The file '{inputFile}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Determine the workbook name (without extension) to use as PDF title
                string workbookTitle = string.IsNullOrEmpty(workbook.FileName)
                    ? "Untitled Workbook"
                    : Path.GetFileNameWithoutExtension(workbook.FileName);

                // Set the workbook's built‑in title property (used by PDF export)
                workbook.BuiltInDocumentProperties.Title = workbookTitle;

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure the title appears in the viewer's title bar
                    DisplayDocTitle = true
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputFile);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF with the specified options
                workbook.Save(outputFile, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputFile}'.");
                Console.WriteLine($"PDF document title set to: '{workbookTitle}'");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}