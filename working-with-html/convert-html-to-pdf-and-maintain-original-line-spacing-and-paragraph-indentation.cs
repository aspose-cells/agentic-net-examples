// Title: Convert an HTML file to PDF while preserving line spacing and paragraph indentation using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert HTML to PDF preserving line breaks and indentation | How to keep original paragraph indentation when exporting HTML as PDF with Aspose.Cells | Aspose.Cells PdfSaveOptions to retain layout of HTML workbook in PDF | Load HTML into Workbook with HtmlLoadOptions and save to PDF without scaling | Set OnePagePerSheet false in Aspose.Cells PDF conversion to maintain multi‑page layout
// Tags: HtmlLoadOptions workbook loading Aspose.Cells | PdfSaveOptions layout retention Aspose.Cells | OnePagePerSheet false PDF output Aspose.Cells | PdfA1b compliance setting Aspose.Cells | convert HTML to PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfConverter
{
    // This example demonstrates loading an HTML file into an Aspose.Cells Workbook using HtmlLoadOptions, configuring PdfSaveOptions (including OnePagePerSheet = false and PdfA1b compliance) to preserve the original line spacing and paragraph indentation, and saving the workbook as a PDF without applying scaling.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: HtmlToPdfConverter <inputHtmlPath> <outputPdfPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];

            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: The input HTML file \"{inputHtmlPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the HTML file into a Workbook.
                // HtmlLoadOptions ensures that the HTML is interpreted as a spreadsheet.
                // The default behavior preserves line breaks, paragraph indentation and other formatting.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Configure PDF save options.
                // Setting OnePagePerSheet = false keeps the original layout (multiple pages only if needed).
                // Compliance = PdfA1b is optional but demonstrates how to set a PDF standard.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b,
                    // Preserve the original line spacing and indentation by not applying any scaling.
                    // The default rendering engine respects the cell styles (including IndentLevel and WrapText).
                    // No additional options are required for line spacing.
                };

                // Save the workbook as PDF.
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"HTML file \"{Path.GetFileName(inputHtmlPath)}\" successfully converted to PDF \"{Path.GetFileName(outputPdfPath)}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
