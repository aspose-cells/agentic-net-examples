// Title: Convert an Excel workbook to PDF and embed the current creation timestamp with Aspose.Cells for .NET
// Common Searches: how to embed creation date in PDF when converting Excel using Aspose.Cells C# | Aspose.Cells set PdfSaveOptions CreatedTime while saving workbook as PDF | C# convert .xlsx to PDF and add audit timestamp with Aspose.Cells | set workbook BuiltInDocumentProperties CreatedTime before PDF export Aspose.Cells | Aspose.Cells PDF/A compliance and creation timestamp example in C#
// Tags: Aspose.Cells PdfSaveOptions CreatedTime property | Excel workbook to PDF with audit timestamp | BuiltInDocumentProperties CreatedTime C# Aspose.Cells | PDF/A compliance option Aspose.Cells | C# convert .xlsx to .pdf using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToPdfWithAudit
{
    // The example loads an Excel workbook, updates its built‑in CreatedTime property to the current time, configures PdfSaveOptions with the same timestamp (optionally enabling PDF/A compliance), and saves the workbook as a PDF while handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output PDF.
            // Adjust these paths as needed for your environment.
            string inputWorkbookPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.Error.WriteLine($"Input file not found: {inputWorkbookPath}");
                    return;
                }

                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // OPTIONAL: Set the workbook's built‑in CreatedTime property.
                // This updates the metadata stored inside the Excel file itself.
                workbook.BuiltInDocumentProperties.CreatedTime = DateTime.Now;

                // Create PdfSaveOptions to control PDF generation.
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Set the creation time that will be embedded into the PDF document.
                // This is the audit timestamp required by the task.
                pdfSaveOptions.CreatedTime = DateTime.Now;

                // You can also set other useful options, e.g., PDF/A compliance for long‑term archiving.
                // Uncomment the following line if PDF/A‑1b compliance is desired.
                // pdfSaveOptions.Compliance = PdfCompliance.PdfA1b;

                // Save the workbook as a PDF using the configured options.
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"Workbook \"{inputWorkbookPath}\" successfully converted to PDF \"{outputPdfPath}\".");
                Console.WriteLine($"PDF creation timestamp set to: {pdfSaveOptions.CreatedTime:u}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
