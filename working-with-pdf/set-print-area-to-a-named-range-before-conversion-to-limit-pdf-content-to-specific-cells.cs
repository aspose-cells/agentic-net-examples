// Title: How to set a worksheet print area and export only that range to PDF with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set worksheet print area before PDF conversion | limit PDF export to A1:D10 range using Aspose.Cells | use PageSetup.PrintArea to create PDF of selected cells in Aspose.Cells | Aspose.Cells PdfSaveOptions export only a specific cell range in C# | convert Excel to PDF with custom print area using Aspose.Cells .NET
// Tags: Aspose.Cells set print area C# | export worksheet range to PDF Aspose.Cells | PageSetup.PrintArea property | PdfSaveOptions OnePagePerSheet | limit PDF output to specific cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SetPrintAreaAndConvertToPdf
{
    // The example loads an XLSX workbook, assigns a custom cell range (e.g., A1:D10) as the worksheet's print area via the PageSetup.PrintArea property, and then saves the workbook as a PDF using PdfSaveOptions with OnePagePerSheet enabled, ensuring that only the defined range appears in the generated PDF.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.pdf";
            const string rangeAddress = "A1:D10"; // Desired print area

            try
            {
                // Verify that the input workbook exists
                if (!File.Exists(inputFile))
                {
                    Console.Error.WriteLine($"Input file not found: {inputFile}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Worksheet worksheet = workbook.Worksheets[0]; // work with the first sheet

                // Set the print area directly (no named‑range API needed)
                worksheet.PageSetup.PrintArea = rangeAddress;
                Console.WriteLine($"Print area set to \"{rangeAddress}\" for worksheet \"{worksheet.Name}\".");

                // Save the workbook as PDF – only the defined print area will be exported
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                workbook.Save(outputFile, pdfOptions);
                Console.WriteLine($"PDF successfully created: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
