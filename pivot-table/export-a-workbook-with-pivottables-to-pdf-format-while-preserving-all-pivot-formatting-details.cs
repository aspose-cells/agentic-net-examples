// Title: Export an Excel workbook containing PivotTables to PDF while retaining pivot formatting using Aspose.Cells for .NET
// Common Searches: C# export Excel file with pivot tables to PDF using Aspose.Cells preserving formatting | How to keep pivot table layout when saving workbook as PDF with Aspose.Cells | Refresh PivotCache before PDF conversion Aspose.Cells C# example | Aspose.Cells PdfSaveOptions settings for pivot tables PDF output | Export pivot table workbook to PDF with PDF/A-1b compliance in .NET
// Tags: Aspose.Cells PDF export pivot tables | PivotCache refresh for PDF generation | PdfSaveOptions OnePagePerSheet false setting | retain pivot table appearance in PDF | PDF/A-1b compliance using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;

// The sample loads an Excel workbook, refreshes each PivotTable via PivotCache.Refresh() and CalculateData(), configures PdfSaveOptions (disabling OnePagePerSheet and AllColumnsInOnePagePerSheet, setting PDF/A‑1b compliance), and saves the workbook as a PDF, preserving the original pivot table layout and formatting.
class Program
{
    static void Main(string[] args)
    {
        // Default input and output file names
        string inputPath = "PivotWorkbook.xlsx";
        string outputPath = "PivotWorkbook.pdf";

        // Allow overriding via command‑line arguments
        if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            inputPath = args[0];
        if (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
            outputPath = args[1];

        try
        {
            // Verify that the input file exists
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Input file not found: {inputPath}");

            // Load the workbook that contains pivot tables
            Workbook workbook = new Workbook(inputPath);

            // Refresh each pivot table to ensure data and formatting are up‑to‑date
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                foreach (PivotTable pivot in sheet.PivotTables)
                {
                    // Use the recommended PivotCache.Refresh() method
                    pivot.PivotCache?.Refresh();
                    pivot.CalculateData();
                }
            }

            // Configure PDF save options to preserve layout and formatting
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Keep the original sheet layout (do not force one page per sheet)
                OnePagePerSheet = false,
                // Do not squeeze all columns onto a single page
                AllColumnsInOnePagePerSheet = false,
                // Use PDF/A‑1b compliance (optional, can be changed)
                Compliance = PdfCompliance.PdfA1b
                // Grid lines and hyperlinks are retained by default in recent versions
            };

            // Save the workbook as PDF with the defined options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Successfully exported '{inputPath}' to PDF: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while exporting the workbook to PDF:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
