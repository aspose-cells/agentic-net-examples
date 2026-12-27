using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsIgnoreErrorsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output PDF file
            string outputPdfPath = "ExportWithIgnoreErrors.pdf";

            // Ensure any previous file is removed
            if (File.Exists(outputPdfPath))
            {
                try
                {
                    File.Delete(outputPdfPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to delete existing file '{outputPdfPath}': {ex.Message}");
                    return;
                }
            }

            // Create a new workbook and add data that will generate errors
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Insert a formula that will cause a division by zero error (#DIV/0!)
            cells["A1"].PutValue("Division by zero test");
            cells["A2"].Formula = "=1/0";

            // Insert another cell with an invalid reference error (#REF!)
            cells["B1"].Formula = "=SUM(UNKNOWN_RANGE)";

            // Force calculation to generate the errors in the workbook
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Formula calculation completed. Errors should now be present in the cells.");
            }
            catch (Exception calcEx)
            {
                // Calculation errors are expected; we continue because we want the errors to exist
                Console.WriteLine($"Formula calculation threw an exception (expected for error cells): {calcEx.Message}");
            }

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Optional: set compliance and other settings as needed
                Compliance = PdfCompliance.PdfA1b,
                OnePagePerSheet = true
                // Note: Aspose.Cells does not expose an IgnoreErrors property for PDF export.
                // Errors in cells are ignored by default during export.
            };

            // Attempt to export the workbook to PDF
            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Export succeeded. PDF saved to '{outputPdfPath}'.");
            }
            catch (Exception exportEx)
            {
                Console.WriteLine($"Export failed with an exception: {exportEx.GetType().Name} - {exportEx.Message}");
                return;
            }

            // Verify that the PDF file was created and is not empty
            if (File.Exists(outputPdfPath))
            {
                FileInfo fi = new FileInfo(outputPdfPath);
                if (fi.Length > 0)
                {
                    Console.WriteLine($"Verification passed: PDF file exists and size is {fi.Length} bytes.");
                }
                else
                {
                    Console.WriteLine("Verification failed: PDF file is empty.");
                }
            }
            else
            {
                Console.WriteLine("Verification failed: PDF file was not created.");
            }
        }
    }
}