// Title: Convert an Excel workbook to PDF/A‑1b while preserving layout and cell formatting with Aspose.Cells for .NET (C#)
// Common Searches: C# how to export Excel to PDF/A-1b preserving original pagination using Aspose.Cells | Aspose.Cells keep cell formatting when saving workbook as PDF in .NET | set OnePagePerSheet false for Excel to PDF conversion with Aspose.Cells C# | calculate formulas before converting Excel file to PDF using Aspose.Cells | save Excel workbook as PDF with layout retention using PdfSaveOptions in C#
// Tags: Aspose.Cells PDF conversion layout preservation | C# Excel to PDF/A-1b using PdfSaveOptions | cell style preservation Aspose.Cells PDF export | OnePagePerSheet false PDF generation Aspose.Cells | evaluate formulas before PDF save Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel workbook, forces formula calculation, configures PdfSaveOptions with OnePagePerSheet = false and PDF/A‑1b compliance, and saves the workbook as a PDF while retaining the original layout and cell formatting.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath;

        if (args.Length >= 1)
        {
            inputPath = args[0];
        }
        else
        {
            Console.Write("Enter the full path to the Excel workbook to convert: ");
            inputPath = Console.ReadLine()?.Trim();
        }

        if (string.IsNullOrEmpty(inputPath) || !File.Exists(inputPath))
        {
            Console.Error.WriteLine("Error: The specified input file does not exist.");
            return;
        }

        if (args.Length >= 2)
        {
            outputPath = args[1];
        }
        else
        {
            // Replace the original extension with .pdf
            outputPath = Path.ChangeExtension(inputPath, ".pdf");
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Ensure that any formulas are evaluated before saving
            workbook.CalculateFormula();

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Keep each worksheet's original pagination
                OnePagePerSheet = false,

                // Use PDF/A-1b compliance for archival compatibility (optional)
                Compliance = PdfCompliance.PdfA1b
            };

            // Save the workbook as a PDF using the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Conversion successful. PDF saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred during conversion: {ex.Message}");
        }
    }
}
