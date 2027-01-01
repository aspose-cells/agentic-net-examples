// Title: Convert HTML to PDF with a filename header on each page using Aspose.Cells for .NET (C#)
// Common Searches: C# convert HTML file to PDF and add the source file name as a header with Aspose.Cells | How to set a custom header for every page when exporting an HTML workbook to PDF in Aspose.Cells | Aspose.Cells PDF export include original HTML filename in page header | Load HTML into an Aspose.Cells workbook and apply a header before saving as PDF | Aspose.Cells example for adding dynamic header text to each PDF page
// Tags: Aspose.Cells HTML to PDF conversion | set worksheet header Aspose.Cells | PdfSaveOptions OnePagePerSheet Aspose.Cells | LoadOptions LoadFormat.Html Aspose.Cells | dynamic filename header PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfWithHeader
{
    // A C# console app that validates input arguments, loads an HTML file into an Aspose.Cells Workbook using LoadOptions with LoadFormat.Html, extracts the file name, assigns it to the center section of each worksheet's header, configures PdfSaveOptions (OnePagePerSheet = false) and saves the workbook as a PDF, handling errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: HtmlToPdfWithHeader <inputHtmlPath> <outputPdfPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found: {inputHtmlPath}");
                return;
            }

            try
            {
                // Load the HTML file into a workbook
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Extract the source file name (without directory) to use in the header
                string sourceFileName = Path.GetFileName(inputHtmlPath);

                // Apply header with the source file name to every worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Center section (1) of the header will contain the file name
                    sheet.PageSetup.SetHeader(1, sourceFileName);
                }

                // Configure PDF save options (optional customizations)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure each worksheet can span multiple PDF pages if needed
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Successfully converted '{inputHtmlPath}' to PDF with header.");
                Console.WriteLine($"Output file: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
