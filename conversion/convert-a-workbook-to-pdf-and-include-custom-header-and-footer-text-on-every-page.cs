// Title: Add custom headers and footers to every worksheet while converting an Excel workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: how to set page header and footer for each worksheet before saving as PDF with Aspose.Cells C# | Aspose.Cells C# convert Excel to PDF with custom header/footer on every page | C# code to add left, center, right header and footer text when exporting workbook to PDF using Aspose.Cells | apply same header and footer to all sheets during Excel to PDF conversion in .NET | Aspose.Cells PDF save options example for header and footer customization C#
// Tags: Aspose.Cells set worksheet header footer | Excel to PDF conversion with custom page headers C# | PdfSaveOptions header footer customization Aspose.Cells | apply header footer to all worksheets Aspose.Cells | C# Aspose.Cells page setup PDF export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithHeaderFooter
{
    // The example loads an Excel file, iterates through each worksheet to assign left, center, and right header and footer text via PageSetup, configures PdfSaveOptions, and saves the workbook as a PDF, ensuring the custom header/footer appears on every page.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Define the header and footer text you want on every page
                string headerLeft = "Company Confidential";
                string headerCenter = "Sales Report";
                string headerRight = "&D &T"; // Date and Time

                string footerLeft = "Prepared by: John Doe";
                string footerCenter = "Page &P of &N";
                string footerRight = "© 2026 MyCompany";

                // Apply header/footer to each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    PageSetup pageSetup = sheet.PageSetup;

                    // Header sections: 0 = left, 1 = center, 2 = right
                    pageSetup.SetHeader(0, headerLeft);
                    pageSetup.SetHeader(1, headerCenter);
                    pageSetup.SetHeader(2, headerRight);

                    // Footer sections: 0 = left, 1 = center, 2 = right
                    pageSetup.SetFooter(0, footerLeft);
                    pageSetup.SetFooter(1, footerCenter);
                    pageSetup.SetFooter(2, footerRight);
                }

                // Configure PDF save options (optional customizations)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: ensure each worksheet starts on a new PDF page
                    OnePagePerSheet = false,
                    // Example: set PDF compliance if needed
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF with the defined options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook successfully converted to PDF with custom header/footer.");
                Console.WriteLine($"Output file: {Path.GetFullPath(outputPath)}");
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
