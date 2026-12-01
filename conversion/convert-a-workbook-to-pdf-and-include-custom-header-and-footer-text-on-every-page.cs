// Title: Add custom headers and footers when converting an Excel workbook to PDF with Aspose.Cells for .NET
// Common Searches: how to set header and footer text for each page when saving Excel as PDF using Aspose.Cells C# | Aspose.Cells add date and time to PDF header in C# | C# convert .xlsx to PDF with page numbers in footer using Aspose.Cells | apply same header and footer to all worksheets before PDF export Aspose.Cells | disable one page per sheet option in Aspose.Cells PDF conversion C# | embed standard Windows fonts while exporting Excel to PDF with Aspose.Cells
// Tags: Aspose.Cells set header footer page setup | Excel to PDF conversion custom headers Aspose.Cells | PdfSaveOptions embed standard windows fonts | OnePagePerSheet false Aspose.Cells PDF export | apply header footer to all worksheets Aspose.Cells | C# add page number to PDF footer Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToPdfWithHeaderFooter
{
    // The example loads an Excel workbook, defines left, center, and right header and footer strings (including date/time and page numbers), applies these settings to every worksheet via PageSetup, configures PdfSaveOptions to embed standard Windows fonts and disable one‑page‑per‑sheet, then saves the workbook as a PDF while handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (can be overridden via command‑line arguments)
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";

            // Verify that the input workbook exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found – {inputPath}");
                return;
            }

            try
            {
                // Load the workbook from the Excel file
                Workbook workbook = new Workbook(inputPath);

                // Header and footer definitions (0 = left, 1 = center, 2 = right)
                string headerLeft   = "Company Confidential";
                string headerCenter = "Sales Report";
                string headerRight  = "&D &T"; // Date and Time

                string footerLeft   = "Prepared by: John Doe";
                string footerCenter = "Page &P of &N"; // Page number of total pages
                string footerRight  = "© 2026 MyCompany";

                // Apply the same header/footer to each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.PageSetup.SetHeader(0, headerLeft);
                    sheet.PageSetup.SetHeader(1, headerCenter);
                    sheet.PageSetup.SetHeader(2, headerRight);

                    sheet.PageSetup.SetFooter(0, footerLeft);
                    sheet.PageSetup.SetFooter(1, footerCenter);
                    sheet.PageSetup.SetFooter(2, footerRight);
                }

                // Configure PDF save options (custom behavior)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    // Embed standard Windows fonts (valid property in current API)
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as PDF using the defined options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook successfully converted to PDF.\nInput : {inputPath}\nOutput: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
