using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfTaggingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file path (change as needed)
            string inputPath = "input.xlsx";
            // Output PDF file path
            string outputPath = "output_tagged.pdf";

            try
            {
                // Load workbook – if the input file does not exist, create a simple workbook for demo purposes
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Use PDF/A-1b compliance – a common requirement for accessible PDFs
                    Compliance = PdfCompliance.PdfA1b,

                    // Enable PDF/UA (Universal Accessibility) tagging by exporting document structure
                    ExportDocumentStructure = true,

                    // Optional: keep one page per worksheet for easier navigation
                    OnePagePerSheet = true,

                    // Optional: embed standard Windows fonts to avoid missing‑font issues
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as a tagged PDF
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as a tagged PDF to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with a few rows of data and basic formatting.
        /// This method is used when the expected input file is not present.
        /// </summary>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header row
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");
            ws.Cells["D1"].PutValue("Total");

            // Sample data
            string[] products = { "Apple", "Banana", "Cherry", "Date" };
            int[] qty = { 10, 20, 15, 5 };
            double[] price = { 0.5, 0.3, 0.8, 1.2 };

            for (int i = 0; i < products.Length; i++)
            {
                int row = i + 2;
                ws.Cells[$"A{row}"].PutValue(products[i]);
                ws.Cells[$"B{row}"].PutValue(qty[i]);
                ws.Cells[$"C{row}"].PutValue(price[i]);
                ws.Cells[$"D{row}"].Formula = $"=B{row}*C{row}";
            }

            // Apply a simple table style to improve visual structure (helps accessibility)
            int totalRows = products.Length + 1;
            // CreateRange(startRow, startColumn, totalRows, totalColumns)
            ws.Cells.CreateRange(0, 0, totalRows, 4).SetStyle(CreateTableStyle(wb));

            // Auto‑fit columns for better layout
            ws.AutoFitColumns();

            return wb;
        }

        /// <summary>
        /// Generates a basic style that mimics a table header and body.
        /// </summary>
        private static Style CreateTableStyle(Workbook wb)
        {
            Style style = wb.CreateStyle();
            style.Font.IsBold = true;
            style.ForegroundColor = System.Drawing.Color.LightGray;
            style.Pattern = BackgroundType.Solid;
            return style;
        }
    }
}