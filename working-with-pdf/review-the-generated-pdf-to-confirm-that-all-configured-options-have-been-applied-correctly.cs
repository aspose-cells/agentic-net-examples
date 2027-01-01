using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.LowCode;

namespace PdfOptionsVerification
{
    // Custom warning callback to capture any warnings during workbook processing or PDF saving
    public class ConsoleWarningCallback : IWarningCallback
    {
        public void Warning(WarningInfo warningInfo)
        {
            // Use the updated property 'Type' instead of the obsolete 'WarningType'
            Console.WriteLine($"[Warning] Type: {warningInfo.Type}, Description: {warningInfo.Description}");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Output PDF path
            string outputPdfPath = "GeneratedReport.pdf";

            // Ensure any previous file is removed
            if (File.Exists(outputPdfPath))
                File.Delete(outputPdfPath);

            try
            {
                // 1. Create a sample workbook with some data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Summary";

                // Populate cells
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["C2"].PutValue(0.5);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["C3"].PutValue(0.6);
                // Add a total formula
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
                sheet.Cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

                // Calculate formulas so that values are stored before PDF conversion
                workbook.CalculateFormula();

                // 2. Configure PDF save options (Title property does not exist; removed)
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = true
                };

                // 3. Assign a warning callback to capture any potential issues
                workbook.Settings.WarningCallback = new ConsoleWarningCallback();

                // 4. Use LowCodePdfSaveOptions to wrap the PdfSaveOptions
                LowCodePdfSaveOptions lowCodeOptions = new LowCodePdfSaveOptions
                {
                    OutputFile = outputPdfPath,
                    PdfOptions = pdfSaveOptions
                };

                // 5. Save the workbook as PDF using the configured options
                workbook.Save(lowCodeOptions.OutputFile, lowCodeOptions.PdfOptions);
                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during PDF generation: {ex.Message}");
                return;
            }

            // Note: PDF verification (e.g., compliance, page count, title) would normally
            // require Aspose.Pdf for .NET. Since that library is not referenced in this
            // project, the verification step is omitted here.
            Console.WriteLine("PDF generation completed.");
        }
    }
}