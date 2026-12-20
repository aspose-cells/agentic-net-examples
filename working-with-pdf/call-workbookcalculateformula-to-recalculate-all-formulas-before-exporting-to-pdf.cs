// Title: Recalculate all formulas in an Excel workbook before saving as PDF with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# calculate all workbook formulas before PDF export | How to refresh Excel formulas using Workbook.CalculateFormula prior to PDF conversion in .NET | C# code to recalculate formulas and save workbook as PDF with PdfSaveOptions | Update dependent cells in Aspose.Cells before generating PDF file | Command‑line tool to convert XLSX to PDF after formula calculation using Aspose.Cells
// Tags: Workbook.CalculateFormula usage | Aspose.Cells PDF export with formula refresh | C# Excel to PDF conversion Aspose.Cells | PdfSaveOptions OnePagePerSheet setting | PDF/A-1b compliance Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an XLSX file into an Aspose.Cells Workbook, calls Workbook.CalculateFormula to ensure all formulas are up‑to‑date, configures PdfSaveOptions (including OnePagePerSheet and PDF/A‑1b compliance), and saves the workbook as a PDF, handling command‑line arguments and basic error reporting.
class Program
{
    static int Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath;

        if (args.Length >= 2)
        {
            inputPath = args[0];
            outputPath = args[1];
        }
        else
        {
            // Default file names in the current directory
            inputPath = "input.xlsx";
            outputPath = "output.pdf";
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.pdf>");
            Console.WriteLine($"No arguments supplied, falling back to defaults: '{inputPath}' -> '{outputPath}'");
        }

        // Validate input file existence
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file '{inputPath}' does not exist.");
            return 1;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Recalculate all formulas in the workbook
            // This ensures that any dependent cells are up‑to‑date before export
            workbook.CalculateFormula();

            // Optional: configure PDF save options (e.g., one page per sheet)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,
                Compliance = PdfCompliance.PdfA1b
            };

            // Save the workbook as PDF
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Successfully recalculated formulas and saved PDF to '{outputPath}'.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An exception occurred during processing:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
            return 2;
        }
    }
}
