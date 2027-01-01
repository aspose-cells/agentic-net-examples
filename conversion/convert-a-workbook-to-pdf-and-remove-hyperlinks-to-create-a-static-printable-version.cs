// Title: Generate a static printable PDF from an Excel workbook while stripping all hyperlinks using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells how to strip hyperlinks from Excel before PDF export | Export .xlsx to PDF without active links using Aspose.Cells .NET | Aspose.Cells PDF/A-1b conversion one page per worksheet example | Replace HYPERLINK formulas with plain text in Excel using Aspose.Cells | Create a hyperlink‑free printable PDF from a workbook in C#
// Tags: hyperlink removal Aspose.Cells | Excel to PDF conversion C# Aspose.Cells | PDF/A-1b compliance Aspose.Cells PDF export | one page per sheet PDF save options | clear hyperlink formulas Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfStatic
{
    // The sample loads an Excel file with Aspose.Cells, iterates through each worksheet to clear the Hyperlinks collection and replace any HYPERLINK formulas with their displayed text, then saves the workbook as a PDF using PdfSaveOptions configured for one page per sheet and PDF/A-1b compliance, producing a static, printable PDF that contains no active hyperlinks.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : Path.ChangeExtension(inputPath, ".pdf");

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Remove all hyperlinks from every worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Clear the Hyperlinks collection
                        sheet.Hyperlinks.Clear();

                        // Additionally, clear hyperlink formulas that may exist in cells
                        // (e.g., =HYPERLINK("url","text"))
                        foreach (Cell cell in sheet.Cells)
                        {
                            if (!string.IsNullOrEmpty(cell.Formula) && cell.Formula.StartsWith("HYPERLINK", StringComparison.OrdinalIgnoreCase))
                            {
                                // Replace the formula with its displayed value (the link text)
                                string displayedText = cell.StringValue;
                                cell.PutValue(displayedText);
                            }
                        }
                    }

                    // Prepare PDF save options (optional customizations can be added here)
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Example: one page per worksheet
                        OnePagePerSheet = true,
                        // Example: compliance to PDF/A-1b for better archival
                        Compliance = PdfCompliance.PdfA1b
                    };

                    // Save the workbook as a PDF file
                    workbook.Save(outputPath, pdfOptions);
                }

                Console.WriteLine($"Workbook successfully converted to static PDF: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
