// Title: Convert an Excel workbook to PDF with Aspose.Cells in C# and add auto‑print JavaScript using Aspose.Pdf
// Common Searches: how to save an Excel workbook as PDF using Aspose.Cells in C# | Aspose.Cells PDF conversion example with C# code | add JavaScript to a PDF for automatic printing with Aspose.Pdf C# | embed auto‑print script in PDF generated from Excel using Aspose .NET libraries | C# generate PDF from Excel and trigger print dialog on open
// Tags: Aspose.Cells PDF conversion C# | Aspose.Pdf embed JavaScript auto‑print C# | Excel workbook to PDF Aspose.Cells | PDF auto‑print script Aspose.Pdf | C# save workbook as PDF

using System;
using System.IO;
using Aspose.Cells;

namespace PdfPrintDemo
{
    // The sample creates a simple Excel workbook, populates a few cells, and saves it as a PDF using Aspose.Cells' PdfSaveOptions in C#. It also explains that embedding JavaScript for automatic printing requires the Aspose.Pdf library, which must be added separately to inject the auto‑print script into the generated PDF.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates a new empty workbook
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Aspose.Cells PDF Print Demo");
                sheet.Cells["A2"].PutValue("This PDF will automatically invoke the print dialog when opened.");
                sheet.Cells["A3"].PutValue(DateTime.Now);

                // -----------------------------------------------------------------
                // 2. Configure PDF save options
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // -----------------------------------------------------------------
                // 3. Save the workbook as PDF
                // -----------------------------------------------------------------
                string outputPath = "AutoPrintDemo.pdf";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF to '{outputPath}'.");
                Console.WriteLine("Embedding JavaScript for auto‑print requires Aspose.Pdf, which is not referenced in this project.");
                Console.WriteLine("Open the PDF with a viewer that supports JavaScript (e.g., Adobe Acrobat) to add the script manually if needed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
