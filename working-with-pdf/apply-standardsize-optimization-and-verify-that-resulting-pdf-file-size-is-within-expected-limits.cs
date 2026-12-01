// Title: Convert Excel to PDF/A‑1b (StandardSize) with Aspose.Cells in C# and verify the file size
// Common Searches: how to save an Excel workbook as PDF/A-1b using Aspose.Cells C# | Aspose.Cells C# PDF size verification after conversion | reduce PDF output size with OnePagePerSheet option in Aspose.Cells | check if generated PDF is under 200KB using C# and Aspose.Cells | apply StandardSize optimization when exporting Excel to PDF with Aspose.Cells
// Tags: Aspose.Cells PdfSaveOptions PDF/A-1b | Excel to PDF size optimization C# | OnePagePerSheet PDF export Aspose.Cells | validate generated PDF file size C# | StandardSize PDF compression Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace StandardSizePdfOptimizationDemo
{
    // The example creates a sample Excel workbook, loads it with Aspose.Cells, configures PdfSaveOptions to use PDF/A‑1b compliance (StandardSize) and the OnePagePerSheet setting, saves the workbook as a PDF, then reads the resulting file size and reports whether it meets a 200 KB maximum threshold.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare a sample workbook (if you already have an input file,
            //    replace the creation block with Workbook workbook = new Workbook(inputPath);)
            // -----------------------------------------------------------------
            string workbookPath = "SampleData.xlsx";
            CreateSampleWorkbook(workbookPath);

            // -----------------------------------------------------------------
            // 2. Load the workbook
            // -----------------------------------------------------------------
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook \"{workbookPath}\" loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Configure PDF save options with StandardSize (PDF/A‑1b) optimization
            //    The StandardSize optimization is achieved by saving the document as
            //    PDF/A‑1b which forces a more compact representation.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Set compliance to PDF/A‑1b – this is the “StandardSize” optimization.
                Compliance = PdfCompliance.PdfA1b,

                // Optional: one page per sheet reduces extra whitespace.
                OnePagePerSheet = true,

                // Optional: embed all fonts (true) or not (false). Not embedding can shrink size.
                // Here we keep the default (true) to ensure visual fidelity.
                // EmbedStandardFonts = false; // uncomment to further reduce size if needed.
            };

            // -----------------------------------------------------------------
            // 4. Save the workbook as PDF using the configured options
            // -----------------------------------------------------------------
            string pdfPath = "OptimizedOutput.pdf";
            try
            {
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF saved to \"{pdfPath}\" using StandardSize optimization.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save PDF: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Verify the resulting PDF file size
            // -----------------------------------------------------------------
            const long ExpectedMaxSizeBytes = 200 * 1024; // 200 KB – adjust as needed for your scenario
            try
            {
                FileInfo pdfInfo = new FileInfo(pdfPath);
                long actualSize = pdfInfo.Length;

                Console.WriteLine($"PDF file size: {actualSize:N0} bytes.");

                if (actualSize <= ExpectedMaxSizeBytes)
                {
                    Console.WriteLine($"SUCCESS: PDF size is within the expected limit of {ExpectedMaxSizeBytes:N0} bytes.");
                }
                else
                {
                    Console.WriteLine($"WARNING: PDF size exceeds the expected limit of {ExpectedMaxSizeBytes:N0} bytes.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to evaluate PDF size: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data for the demo.
        /// </summary>
        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate header
                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["C1"].PutValue("Unit Price");
                ws.Cells["D1"].PutValue("Total");

                // Sample rows
                string[] products = { "Laptop", "Smartphone", "Tablet", "Monitor", "Keyboard" };
                Random rnd = new Random();

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2;
                    ws.Cells[$"A{row}"].PutValue(products[i]);
                    int qty = rnd.Next(1, 20);
                    double price = Math.Round(rnd.NextDouble() * 900 + 100, 2);
                    ws.Cells[$"B{row}"].PutValue(qty);
                    ws.Cells[$"C{row}"].PutValue(price);
                    ws.Cells[$"D{row}"].Formula = $"=B{row}*C{row}";
                }

                // Add a total sum row
                int totalRow = products.Length + 3;
                ws.Cells[$"C{totalRow}"].PutValue("Grand Total:");
                ws.Cells[$"D{totalRow}"].Formula = $"=SUM(D2:D{totalRow - 1})";

                // Calculate formulas so that the PDF shows evaluated values
                wb.CalculateFormula();

                wb.Save(path, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at \"{path}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample workbook: {ex.Message}");
                throw;
            }
        }
    }
}
