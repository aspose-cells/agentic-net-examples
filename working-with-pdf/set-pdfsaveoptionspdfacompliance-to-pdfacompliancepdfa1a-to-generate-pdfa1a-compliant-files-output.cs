using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfAComplianceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string outputPdfPath = "PdfA1a_Compliant_Output.pdf";

            try
            {
                // Create a new workbook and access the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Aspose.Cells PDF/A‑1a Compliance Demo");
                sheet.Cells["A2"].PutValue("Generated on:");
                sheet.Cells["B2"].PutValue(DateTime.Now);
                sheet.Cells["A3"].PutValue("Sample numeric value:");
                sheet.Cells["B3"].PutValue(12345.6789);
                sheet.Cells["A4"].PutValue("Formula example (SUM):");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the result is stored in the workbook
                workbook.CalculateFormula();

                // Configure PDF save options for PDF/A‑1a compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set the compliance level to PDF/A‑1a
                    Compliance = PdfCompliance.PdfA1a,

                    // Optional: ensure each worksheet starts on a new page (common for PDF/A)
                    OnePagePerSheet = true
                };

                // Save the workbook as a PDF/A‑1a compliant file
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF/A‑1a compliant file successfully created at: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while generating the PDF/A‑1a file:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}