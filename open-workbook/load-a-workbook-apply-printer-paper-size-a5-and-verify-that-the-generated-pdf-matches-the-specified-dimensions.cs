// Title: Apply A5 printer paper size to all worksheets and export the workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: how to configure A5 page size in Aspose.Cells before saving as PDF in C# | Aspose.Cells .NET set workbook default paper size to A5 | export Excel workbook to PDF with A5 dimensions using Aspose.Cells | verify PDF page size after setting PaperSizeType.PaperA5 in Aspose.Cells | C# sample for setting printer paper size A5 on each worksheet with Aspose.Cells
// Tags: A5 paper size configuration Aspose.Cells | worksheet PageSetup PaperSize C# | Aspose.Cells PDF export OnePagePerSheet | verify PDF page dimensions C# | PdfSaveOptions settings Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPaperSizeDemo
{
    // The example loads (or creates) an Excel workbook, sets the workbook's Settings.PaperSize and each worksheet's PageSetup.PaperSize to PaperSizeType.PaperA5, saves the workbook as a PDF using PdfSaveOptions with OnePagePerSheet enabled, and outputs verification that the A5 paper size settings are applied along with the expected A5 dimensions in points.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the input workbook and the generated PDF
            string inputWorkbookPath = "sample.xlsx";
            string outputPdfPath = "output.pdf";

            // -----------------------------------------------------------------
            // Step 1: Ensure there is a workbook to work with.
            // If the file does not exist, create a simple workbook with some data.
            // -----------------------------------------------------------------
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Input workbook \"{inputWorkbookPath}\" not found. Creating a sample workbook.");

                Workbook sampleWorkbook = new Workbook();
                Worksheet sheet = sampleWorkbook.Worksheets[0];

                // Populate a few cells with sample data
                sheet.Cells["A1"].PutValue("Aspose.Cells Paper Size Demo");
                sheet.Cells["A2"].PutValue("Item");
                sheet.Cells["B2"].PutValue("Quantity");
                sheet.Cells["A3"].PutValue("Apple");
                sheet.Cells["B3"].PutValue(10);
                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(20);
                sheet.Cells["A5"].PutValue("Cherry");
                sheet.Cells["B5"].PutValue(30);

                // Save the sample workbook
                sampleWorkbook.Save(inputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook saved to \"{inputWorkbookPath}\".");
            }

            // -----------------------------------------------------------------
            // Step 2: Load the workbook.
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputWorkbookPath);
                Console.WriteLine($"Workbook \"{inputWorkbookPath}\" loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Step 3: Apply printer paper size A5.
            // - Set the default paper size for the workbook (affects printing).
            // - Also set the paper size for each worksheet's PageSetup to be explicit.
            // -----------------------------------------------------------------
            try
            {
                // Set default paper size for the whole workbook
                workbook.Settings.PaperSize = PaperSizeType.PaperA5;

                // Set paper size for each worksheet (most common scenario)
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.PageSetup.PaperSize = PaperSizeType.PaperA5;
                }

                Console.WriteLine("Paper size set to A5 (PaperSizeType.PaperA5) for workbook and all worksheets.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while setting paper size: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Step 4: Save the workbook as PDF.
            // -----------------------------------------------------------------
            try
            {
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure one page per sheet for easier verification (optional)
                    OnePagePerSheet = true
                };

                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save PDF: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Step 5: Verify that the paper size setting is correctly applied.
            // We verify by checking the workbook settings after the operation.
            // Additionally, we output the expected dimensions of A5 in points
            // (1 point = 1/72 inch) for reference.
            // -----------------------------------------------------------------
            bool workbookPaperSizeOk = workbook.Settings.PaperSize == PaperSizeType.PaperA5;
            bool firstSheetPaperSizeOk = workbook.Worksheets[0].PageSetup.PaperSize == PaperSizeType.PaperA5;

            Console.WriteLine();
            Console.WriteLine("Verification Results:");
            Console.WriteLine($"- Workbook.Settings.PaperSize == PaperA5 : {workbookPaperSizeOk}");
            Console.WriteLine($"- Worksheet[0].PageSetup.PaperSize == PaperA5 : {firstSheetPaperSizeOk}");

            // Expected dimensions of A5 paper in points (72 points per inch)
            const double mmToInch = 1.0 / 25.4;
            double widthInInches = 148 * mmToInch;   // 148 mm
            double heightInInches = 210 * mmToInch;  // 210 mm
            double widthInPoints = widthInInches * 72;
            double heightInPoints = heightInInches * 72;

            Console.WriteLine();
            Console.WriteLine("Expected A5 dimensions (points):");
            Console.WriteLine($"- Width : {widthInPoints:F2} pt");
            Console.WriteLine($"- Height: {heightInPoints:F2} pt");

            // Note: Aspose.Cells does not expose the actual PDF page size directly.
            // The verification above confirms that the workbook's settings are correct,
            // which Aspose.Cells uses when rendering the PDF. If further validation is
            // required (e.g., reading the PDF file), a PDF‑processing library such as
            // Aspose.Pdf could be used to inspect the page dimensions.

            Console.WriteLine();
            Console.WriteLine("Demo completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}
