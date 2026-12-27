using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;               // For PdfCompliance enum
using Aspose.Cells.Rendering.PdfSecurity; // For PdfSecurityOptions if needed

namespace AsposeCellsPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // If the input file does not exist, a new workbook will be created.
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            Workbook workbook = null;

            try
            {
                // Load an existing workbook if it exists; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "DemoSheet";

                    // Populate some sample data.
                    sheet.Cells["A1"].PutValue("Aspose.Cells PDF Export Demo");
                    sheet.Cells["A2"].PutValue(DateTime.Now);
                    sheet.Cells["A3"].PutValue(12345);
                    sheet.Cells["A4"].Formula = "=SUM(A3:A3)";
                    workbook.CalculateFormula();
                }

                // Configure PDF save options.
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    // Create a PDF/A-1b compliant document.
                    Compliance = PdfCompliance.PdfA1b,

                    // Export each worksheet on a separate page.
                    OnePagePerSheet = true

                    // Uncomment and adjust security options as needed.
                    // SecurityOptions = new PdfSecurityOptions
                    // {
                    //     UserPassword = "user",
                    //     OwnerPassword = "owner",
                    //     Permissions = PdfPermissions.Print | PdfPermissions.Modify
                    // }
                };

                // Save the workbook to PDF using the configured options.
                workbook.Save(outputPath, pdfSaveOptions);

                Console.WriteLine($"Workbook successfully saved to PDF: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure resources are released.
                workbook?.Dispose();
            }
        }
    }
}