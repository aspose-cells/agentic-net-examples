using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    /// <summary>
    /// Entry point. Expects two arguments:
    /// 1. Path to the source CSV file.
    /// 2. Desired output PDF file path.
    /// </summary>
    static void Main(string[] args)
    {
        if (args.Length != 2)
        {
            Console.WriteLine("Usage: Program.exe <input.csv> <output.pdf>");
            return;
        }

        string csvPath = args[0];
        string pdfPath = args[1];

        if (!File.Exists(csvPath))
        {
            Console.WriteLine($"Error: CSV file not found at '{csvPath}'.");
            return;
        }

        try
        {
            // Load CSV with explicit options to preserve data types and delimiters
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                Separator = ',',               // CSV delimiter
                HasTextQualifier = true,       // Respect quoted fields
                TextQualifier = '\"',
                ConvertNumericData = true,
                ConvertDateTimeData = true,
                // Ensure the first row is treated as data (no header rows)
                HeaderRowsCount = 0,
                // Auto-detect column widths later
                AutoFilter = false
            };

            // Load the workbook from the CSV file
            Workbook workbook = new Workbook(csvPath, loadOptions);
            Worksheet sheet = workbook.Worksheets[0];

            // Auto‑fit columns so that the PDF reflects the exact width of the data
            sheet.AutoFitColumns();

            // Configure page setup to keep all columns on a single page width
            sheet.PageSetup.FitToPagesWide = 1;   // Fit all columns to one page width
            sheet.PageSetup.FitToPagesTall = 0;   // Unlimited rows per page

            // Optional: set margins if needed (default margins are usually fine)
            // sheet.PageSetup.LeftMargin = 0.5;
            // sheet.PageSetup.RightMargin = 0.5;
            // sheet.PageSetup.TopMargin = 0.5;
            // sheet.PageSetup.BottomMargin = 0.5;

            // Prepare PDF save options – keep default rendering which respects column widths
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // OnePagePerSheet = false; // already controlled by FitToPagesWide
                Compliance = PdfCompliance.PdfA1b // optional, ensures PDF/A compliance
            };

            // Save the workbook as PDF
            workbook.Save(pdfPath, pdfOptions);

            Console.WriteLine($"Successfully converted '{csvPath}' to PDF at '{pdfPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}