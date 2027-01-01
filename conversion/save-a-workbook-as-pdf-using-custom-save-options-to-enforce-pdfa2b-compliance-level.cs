// Title: Export an Aspose.Cells workbook to a PDF/A‑2b compliant PDF using C# PdfSaveOptions
// Common Searches: C# Aspose.Cells how to generate PDF/A-2b compliant PDF from Excel | Aspose.Cells PdfSaveOptions set compliance to PDF/A-2b in .NET | Export Excel worksheet to PDF/A-2b with one page per sheet using Aspose.Cells | Save workbook as PDF/A-2b using Aspose.Cells library in C# | Configure PDF/A-2b compliance when converting Excel to PDF with Aspose.Cells
// Tags: Aspose.Cells PDF/A-2b export | PdfSaveOptions compliance configuration | C# Excel to PDF/A-2b conversion | OnePagePerSheet option for PDF output | Workbook.Save PDF/A-2b using Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The sample creates a workbook, populates cells with text, a date, and a formula, evaluates the formula, configures PdfSaveOptions with Compliance = PdfA2b and OnePagePerSheet = true, and saves the workbook as a PDF/A‑2b compliant file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            sheet.Cells["A1"].PutValue("PDF/A‑2b Compliance Demo");
            sheet.Cells["A2"].PutValue(DateTime.Now);
            sheet.Cells["B1"].PutValue(150);
            sheet.Cells["B2"].Formula = "=SUM(B1)";

            // Ensure formulas are evaluated before saving
            workbook.CalculateFormula();

            // Configure PDF save options to enforce PDF/A‑2b compliance
            PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
            {
                // Set the compliance level to PDF/A‑2b
                Compliance = PdfCompliance.PdfA2b,

                // Optional: one page per worksheet for better pagination
                OnePagePerSheet = true
            };

            // Define the output PDF file path
            string outputFile = "DemoPdfA2b.pdf";

            // Save the workbook as a PDF/A‑2b compliant document
            workbook.Save(outputFile, pdfSaveOptions);

            Console.WriteLine($"Workbook successfully saved as PDF/A‑2b to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
