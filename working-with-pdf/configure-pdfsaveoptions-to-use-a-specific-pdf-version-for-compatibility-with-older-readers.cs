using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleData";

            sheet.Cells["A1"].PutValue("Aspose.Cells PDF Compatibility Demo");
            sheet.Cells["A2"].PutValue(DateTime.Now);
            sheet.Cells["B1"].PutValue(42);
            sheet.Cells["B2"].Formula = "=SUM(B1,10)";

            // Calculate any formulas before saving.
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 2. Configure PdfSaveOptions to target an older PDF version.
            //    PDF/A‑1b corresponds to PDF 1.4 and is widely supported by
            //    legacy PDF readers.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Set the PDF compliance level.
                Compliance = PdfCompliance.PdfA1b,

                // Optional: keep each worksheet on a separate page.
                OnePagePerSheet = true
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook as a PDF using the configured options.
            // -----------------------------------------------------------------
            string outputFile = "CompatibleOutput.pdf";
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"PDF successfully saved to '{outputFile}' with compliance {pdfOptions.Compliance}.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while creating the PDF:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}