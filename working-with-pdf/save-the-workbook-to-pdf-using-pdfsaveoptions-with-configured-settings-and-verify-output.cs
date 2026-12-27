using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfSaveDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define output PDF path (in the same folder as the executable)
            string outputPdfPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "DemoOutput.pdf");

            try
            {
                // -------------------------------------------------
                // 1. Create a sample workbook and populate data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Add some sample data
                cells["A1"].PutValue("Aspose.Cells PDF Save Demo");
                cells["A2"].PutValue("Date:");
                cells["B2"].PutValue(DateTime.Now);
                cells["A4"].PutValue("Item");
                cells["B4"].PutValue("Quantity");
                cells["A5"].PutValue("Apple");
                cells["B5"].PutValue(10);
                cells["A6"].PutValue("Orange");
                cells["B6"].PutValue(15);
                cells["A7"].PutValue("Total");
                cells["B7"].Formula = "SUM(B5:B6)";

                // Calculate formulas so that the total is evaluated before saving
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 2. Configure PDF save options
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example settings – adjust as needed
                    Compliance = PdfCompliance.PdfA1b,          // Generate PDF/A-1b compliant file
                    OnePagePerSheet = true,                    // Each worksheet on a separate page
                    EmbedStandardWindowsFonts = true,          // Embed standard Windows fonts
                    DisplayDocTitle = true                     // Show document title in PDF viewer
                };

                // -------------------------------------------------
                // 3. Save the workbook to PDF using the configured options
                // -------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved to PDF at: {outputPdfPath}");

                // -------------------------------------------------
                // 4. Verify the output file
                // -------------------------------------------------
                if (File.Exists(outputPdfPath))
                {
                    FileInfo fi = new FileInfo(outputPdfPath);
                    if (fi.Length > 0)
                    {
                        Console.WriteLine($"Verification succeeded: PDF file exists and size is {fi.Length} bytes.");
                    }
                    else
                    {
                        Console.WriteLine("Verification failed: PDF file size is zero bytes.");
                    }
                }
                else
                {
                    Console.WriteLine("Verification failed: PDF file was not created.");
                }
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup – uncomment if you want to delete the file after verification
                // if (File.Exists(outputPdfPath))
                // {
                //     File.Delete(outputPdfPath);
                //     Console.WriteLine("Cleaned up generated PDF file.");
                // }
            }
        }
    }
}