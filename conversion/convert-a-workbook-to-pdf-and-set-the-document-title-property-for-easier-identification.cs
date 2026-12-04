// Title: Convert an Excel workbook to PDF and embed a custom document title with Aspose.Cells for .NET
// Common Searches: how to set PDF document title when converting Excel to PDF with Aspose.Cells C# | Aspose.Cells C# convert .xlsx to .pdf and add metadata title | C# example using PdfSaveOptions to display document title in PDF | set built‑in document property Title before saving workbook as PDF using Aspose.Cells | save Excel workbook as PDF with custom title metadata in .NET
// Tags: Aspose.Cells PDF conversion with document title | PdfSaveOptions title display option | built-in Title property assignment | Excel to PDF metadata using Aspose.Cells | C# Aspose.Cells workbook.Save to PDF

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithTitle
{
    // Loads an Excel file with Aspose.Cells, assigns a value to the built‑in Title property, configures PdfSaveOptions to show the title in PDF viewers, and saves the workbook as a PDF.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";
            string documentTitle = "Converted Workbook PDF";

            try
            {
                // Validate input file
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Set the built‑in document property "Title"
                // This property is written into the PDF metadata when saved.
                workbook.BuiltInDocumentProperties["Title"].Value = documentTitle;

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Instruct PDF viewers to display the document title in the title bar
                    DisplayDocTitle = true
                };

                // Save as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully saved PDF to \"{outputPath}\" with title \"{documentTitle}\".");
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
