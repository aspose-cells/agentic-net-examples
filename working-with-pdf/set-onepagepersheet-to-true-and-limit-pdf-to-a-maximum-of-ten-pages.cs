using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                // Load an existing workbook or create a sample one if it does not exist
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a sample workbook...");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Render each worksheet on a single page
                    OnePagePerSheet = true,

                    // Set PDF/A-1b compliance (optional)
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF with the configured options
                Console.WriteLine($"Saving PDF to \"{outputPath}\" with OnePagePerSheet=true...");
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine("PDF saved successfully.");

                // Note: Aspose.Cells does not provide a direct MaxPages property.
                // If a strict page limit is required, additional processing with
                // a PDF library would be needed after the PDF is generated.
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with multiple rows and columns to demonstrate pagination.
        /// </summary>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate header
            ws.Cells["A1"].PutValue("ID");
            ws.Cells["B1"].PutValue("Name");
            ws.Cells["C1"].PutValue("Value");

            // Add enough rows to potentially exceed many pages when not using OnePagePerSheet
            for (int i = 2; i <= 200; i++)
            {
                ws.Cells[$"A{i}"].PutValue(i - 1);
                ws.Cells[$"B{i}"].PutValue($"Item {i - 1}");
                ws.Cells[$"C{i}"].PutValue((i - 1) * 10);
            }

            // Apply a simple style for readability
            Style style = wb.CreateStyle();
            style.Font.IsBold = true;
            ws.Cells.CreateRange("A1:C1").ApplyStyle(style, new StyleFlag { FontBold = true });

            // Adjust column widths
            ws.AutoFitColumns();

            return wb;
        }
    }
}