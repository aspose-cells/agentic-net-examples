// Title: Generate a PDF/A‑1a compliant PDF from an Excel workbook using Aspose.Cells in C#
// Common Searches: Aspose.Cells C# export Excel to PDF/A-1a for archival compliance | set PdfSaveOptions.Compliance to PdfA1a in Aspose.Cells example | how to create PDF/A-1a PDF from .xlsx using Aspose.Cells .NET | C# code to convert Excel file to PDF/A-1a with one page per sheet | Aspose.Cells PDF/A-1a compliance setting for PDF generation
// Tags: Aspose.Cells PDF/A-1a export | PdfSaveOptions compliance setting | C# Excel to PDF/A-1a conversion | OnePagePerSheet PDF generation | archival PDF creation .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The program loads an Excel workbook, configures PdfSaveOptions with PdfCompliance.PdfA1a and OnePagePerSheet enabled, then saves the workbook as a PDF/A‑1a compliant file, handling missing input files and runtime exceptions.
class Program
{
    static void Main(string[] args)
    {
        // Path to the source Excel file
        const string inputFile = "input.xlsx";

        // Desired output PDF file path
        const string outputFile = "output_PdfA1a.pdf";

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputFile))
        {
            Console.WriteLine($"Error: The input file \"{inputFile}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the Excel file
            Workbook workbook = new Workbook(inputFile);

            // Create PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Set the PDF compliance level to PDF/A‑1a
            pdfOptions.Compliance = PdfCompliance.PdfA1a;

            // Optional: force each worksheet onto a separate PDF page
            pdfOptions.OnePagePerSheet = true;

            // Save the workbook as a PDF/A‑1a compliant document
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"PDF/A‑1a file successfully created at \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while converting the workbook to PDF/A‑1a:");
            Console.WriteLine(ex.Message);
        }
    }
}
