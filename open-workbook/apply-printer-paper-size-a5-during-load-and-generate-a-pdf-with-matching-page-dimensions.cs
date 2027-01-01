// Title: Convert an Excel workbook to PDF with A5 page dimensions using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set A5 paper size before saving workbook as PDF | how to apply A5 printer paper size to all worksheets in Aspose.Cells | generate PDF from Excel with matching A5 page size using Aspose.Cells | C# Aspose.Cells PDF conversion preserving A5 page layout | set Workbook.Settings.PaperSize to A5 for PDF export in .NET
// Tags: Workbook.Settings.PaperSize A5 Aspose.Cells | Worksheet.PageSetup A5 paper size | Excel to PDF conversion A5 page dimensions | Aspose.Cells PDFSaveOptions default page size | C# set printer paper size A5 Aspose.Cells | export workbook as PDF with A5 layout

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel file with Aspose.Cells, sets the default printer paper size to A5 via Workbook.Settings and each worksheet's PageSetup, and then saves the workbook as a PDF using PdfSaveOptions, resulting in a PDF that matches A5 page dimensions.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (can be overridden via command‑line arguments)
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.pdf";

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Apply A5 paper size as the default printer paper size
            workbook.Settings.PaperSize = PaperSizeType.PaperA5;

            // Ensure each worksheet uses the same paper size for printing
            foreach (Worksheet ws in workbook.Worksheets)
            {
                ws.PageSetup.PaperSize = PaperSizeType.PaperA5;
            }

            // Prepare PDF save options (no special options required for page size)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: keep one page per sheet if you want each sheet on its own page
                // OnePagePerSheet = true
            };

            // Save the workbook as PDF
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully generated at \"{outputPath}\" with A5 page dimensions.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}
