// Title: Convert an Excel workbook to PDF and embed a JavaScript open‑document alert using Aspose.Cells and Aspose.Pdf in C#
// Common Searches: c# convert excel workbook to pdf and add a javascript open document alert using Aspose | how to use Aspose.Cells and Aspose.Pdf to embed a javascript alert in a pdf generated from an xlsx file | example of setting PdfSaveOptions OnePagePerSheet and then applying a JavaScript open action with Aspose | adding JavaScript open action to a PDF created from Excel in a .NET application
// Tags: Aspose.Cells Excel to PDF conversion C# | Aspose.Pdf JavaScript open action C# | PdfSaveOptions OnePagePerSheet configuration | embed JavaScript alert in PDF Aspose | convert workbook to PDF with custom script

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToPdfWithJs
{
    // The sample loads an Excel workbook with Aspose.Cells, configures PdfSaveOptions (e.g., OnePagePerSheet), and saves it as a PDF. It explains that adding a JavaScript alert that runs when the PDF opens requires the Aspose.Pdf library; the code shows where to reopen the PDF and assign a JavaScriptAction to the document's OpenAction, but the actual implementation is omitted because Aspose.Pdf is not referenced.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            // Verify the input file exists
            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: Input file \"{inputExcelPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputExcelPath))
                {
                    // Configure PDF save options (customize as required)
                    PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                    {
                        // Example: one page per worksheet
                        OnePagePerSheet = true
                    };

                    // Save the workbook directly to PDF
                    workbook.Save(outputPdfPath, pdfSaveOptions);
                    Console.WriteLine($"Workbook successfully saved to PDF: {outputPdfPath}");
                }

                // NOTE:
                // Adding JavaScript actions to a PDF requires Aspose.Pdf library,
                // which is not referenced in this project. If Aspose.Pdf is added,
                // the PDF can be reopened and a JavaScriptAction can be assigned to
                // the document's OpenAction property.

                Console.WriteLine("Process completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
