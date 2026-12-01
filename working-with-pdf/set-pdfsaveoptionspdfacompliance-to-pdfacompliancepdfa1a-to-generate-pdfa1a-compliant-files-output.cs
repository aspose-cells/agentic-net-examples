// Title: Create a PDF/A‑1a compliant PDF from an Excel workbook with Aspose.Cells in C#
// Common Searches: how to export an Excel workbook to PDF/A‑1a using Aspose.Cells C# | Aspose.Cells set PdfSaveOptions.Compliance to PdfCompliance.PdfA1a example | C# code to generate PDF/A‑1a compliant PDF from worksheet with one page per sheet | saving Excel as PDF/A‑1a with Aspose.Cells PdfSaveOptions settings | sample program for PDF/A‑1a compliance in Aspose.Cells C#
// Tags: Aspose.Cells PDF/A‑1a compliance | PdfSaveOptions.Compliance property | export Excel to PDF/A‑1a C# | one page per worksheet PDF export Aspose | generate PDF/A‑1a from workbook Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfAComplianceDemo
{
    // The example creates a new Workbook, fills cells with sample data and a SUM formula, calculates formulas, configures PdfSaveOptions with Compliance = PdfCompliance.PdfA1a and OnePagePerSheet = true, and saves the workbook as a PDF/A‑1a compliant file named Output_PdfA1a_Compliant.pdf.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output PDF file name
            string outputPdfPath = "Output_PdfA1a_Compliant.pdf";

            try
            {
                // Create a new workbook and add some sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Populate cells with sample content
                sheet.Cells["A1"].PutValue("PDF/A‑1a Compliance Demo");
                sheet.Cells["A2"].PutValue("Generated on:");
                sheet.Cells["B2"].PutValue(DateTime.Now);
                sheet.Cells["A4"].PutValue("Item");
                sheet.Cells["B4"].PutValue("Quantity");
                sheet.Cells["A5"].PutValue("Apples");
                sheet.Cells["B5"].PutValue(120);
                sheet.Cells["A6"].PutValue("Oranges");
                sheet.Cells["B6"].PutValue(85);
                sheet.Cells["A7"].PutValue("Total");
                sheet.Cells["B7"].Formula = "=SUM(B5:B6)";

                // Calculate formulas so that the total is evaluated before saving
                workbook.CalculateFormula();

                // Configure PDF save options for PDF/A‑1a compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set the compliance level to PDF/A‑1a
                    Compliance = PdfCompliance.PdfA1a,

                    // Optional: one page per worksheet for clearer output
                    OnePagePerSheet = true
                };

                // Save the workbook as a PDF/A‑1a compliant file
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF/A‑1a compliant file has been created successfully: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF/A‑1a file:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
