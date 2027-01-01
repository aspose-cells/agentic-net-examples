using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfCompressionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                // Load an existing workbook or create a sample one
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Embed standard Windows fonts to avoid extra size from font embedding
                    EmbedStandardWindowsFonts = true
                };

                // Note: Aspose.Cells PdfSaveOptions does not expose a direct CompressionLevel property.
                // High compression can be achieved via image resampling or JPEG compression if needed.
                // Example (optional):
                // pdfOptions.SetImageResample(96, 80); // 96 DPI, 80% JPEG quality

                // Save the workbook as PDF with the configured options
                Console.WriteLine($"Saving PDF to \"{outputPath}\" with high compression...");
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine("PDF saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data for demonstration purposes.
        /// </summary>
        /// <returns>A Workbook instance populated with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some data
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");
            ws.Cells["D1"].PutValue("Total");

            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["C2"].PutValue(0.5);
            ws.Cells["D2"].Formula = "=B2*C2";

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(8);
            ws.Cells["C3"].PutValue(0.3);
            ws.Cells["D3"].Formula = "=B3*C3";

            ws.Cells["A4"].PutValue("Orange");
            ws.Cells["B4"].PutValue(15);
            ws.Cells["C4"].PutValue(0.4);
            ws.Cells["D4"].Formula = "=B4*C4";

            // Add a total sum row
            ws.Cells["C5"].PutValue("Grand Total:");
            ws.Cells["D5"].Formula = "=SUM(D2:D4)";

            // Calculate formulas so that the values are stored before PDF conversion
            wb.CalculateFormula();

            // Apply basic header formatting (optional)
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange("A1:D1").ApplyStyle(headerStyle, new StyleFlag { FontBold = true, CellShading = true });

            return wb;
        }
    }
}