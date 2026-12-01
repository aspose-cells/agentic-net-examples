// Title: Create a PDF/A‑1a compliant PDF from an Excel workbook using Aspose.Cells PdfSaveOptions in C#
// Common Searches: how to generate PDF/A-1a from Excel using Aspose.Cells in C# | set PdfSaveOptions.Compliance to PdfA1a for archival PDF with Aspose.Cells | C# Aspose.Cells embed fonts when saving workbook as PDF/A-1a
// Tags: Aspose.Cells PDF/A-1a generation | PdfSaveOptions compliance setting | standard Windows font embedding PDF/A | ISO 19005-1 compliance with Aspose.Cells | C# Excel to PDF/A conversion

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel workbook, configures PdfSaveOptions with PdfCompliance.PdfA1a and explicit font embedding, then saves the file as a PDF/A‑1a compliant document suitable for long‑term archival.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the source Excel workbook.
            // Replace with an existing file path or ensure the file exists in the working directory.
            string sourceFile = "input.xlsx";

            // Path for the generated PDF/A‑1a compliant document.
            string outputFile = "output_PdfA1a.pdf";

            // Load the workbook.
            Workbook workbook = new Workbook(sourceFile);

            // Create PDF save options.
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Set the compliance level to PDF/A‑1a (ISO 19005‑1).
            pdfOptions.Compliance = PdfCompliance.PdfA1a;

            // PDF/A requires fonts to be embedded. This property is true by default for PDF/A,
            // but we set it explicitly for clarity.
            pdfOptions.EmbedStandardWindowsFonts = true;

            // Save the workbook as a PDF/A‑1a compliant file.
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"PDF/A‑1a file created successfully: {outputFile}");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
