// Title: How to convert an HTML file to PDF and add a Roman‑numeral page footer using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert HTML file to PDF with custom footer | Add Roman numeral page numbers to PDF generated from HTML using Aspose.Cells | Set left‑aligned footer with &R and &A placeholders in an Aspose.Cells workbook | Control PDF page layout when saving an HTML workbook with PdfSaveOptions in Aspose.Cells | Aspose.Cells example for HTML to PDF conversion with page numbering in Roman numerals
// Tags: Aspose.Cells HTML to PDF conversion C# | SetFooter Roman numeral page numbers | PdfSaveOptions OnePagePerSheet false | Workbook load HTML as spreadsheet | PageSetup left footer &R &A placeholders

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfWithRomanFooter
{
    // The program validates input arguments, loads an HTML file into an Aspose.Cells Workbook, ensures worksheets exist, configures a left‑aligned footer on each sheet using the &R (current page) and &A (total pages) placeholders to display Roman numerals, optionally sets PdfSaveOptions with OnePagePerSheet = false, and saves the workbook as a PDF while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToPdfWithRomanFooter <inputHtmlPath> <outputPdfPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];

            // Verify that the input HTML file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: The input HTML file \"{inputHtmlPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the HTML file into a workbook.
                // Aspose.Cells can interpret an HTML file as a spreadsheet.
                Workbook workbook = new Workbook(inputHtmlPath);

                // Ensure there is at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: No worksheets were created from the HTML file.");
                    return;
                }

                // Configure the footer for each worksheet to show page numbers in Roman numerals.
                // Excel footer sections:
                //   0 - left, 1 - center, 2 - right
                //   &R - current page number in Roman numerals
                //   &A - total pages in Roman numerals
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Example footer: "Page I of V"
                    sheet.PageSetup.SetFooter(0, "Page &R of &A");
                }

                // Optional: customize PDF save options (e.g., compliance, one page per sheet)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: ensure each worksheet is saved on a separate PDF page.
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF.
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{inputHtmlPath}\" to PDF with Roman numeral footers.");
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
