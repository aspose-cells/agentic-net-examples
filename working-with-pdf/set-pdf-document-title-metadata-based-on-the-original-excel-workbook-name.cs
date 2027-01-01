using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfMetadata
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfMetadata <input_excel_path> <output_pdf_path>");
                return;
            }

            string inputExcelPath = args[0];
            string outputPdfPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: The input file \"{inputExcelPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the Excel workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Determine the title for the PDF (use the workbook file name without extension)
                string pdfTitle = Path.GetFileNameWithoutExtension(inputExcelPath);

                // Set the document title metadata via built‑in document properties
                workbook.BuiltInDocumentProperties["Title"].Value = pdfTitle;

                // Configure PDF save options (optional settings can be added here)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();
                // Example of setting other options:
                // pdfOptions.Compliance = PdfCompliance.PdfA1b;
                // pdfOptions.OnePagePerSheet = true;

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to \"{outputPdfPath}\" with title \"{pdfTitle}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}