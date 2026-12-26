using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsPdfCustomText
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PDF file
            const string outputPdfPath = "CustomTextOutput.pdf";

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Add some sample data (optional, just to have a visible sheet)
                // ------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("Sample Data");
                worksheet.Cells["A2"].PutValue(123);
                worksheet.Cells["B1"].PutValue(DateTime.Now);
                worksheet.Cells["B2"].PutValue(456.78);

                // ------------------------------------------------------------
                // 2. Add a rectangle shape that will hold the custom text.
                //    The shape's position is defined by row/column indices and
                //    pixel offsets – this gives precise placement in the final PDF.
                // ------------------------------------------------------------
                int upperLeftRow = 2;            // Row 3 (zero‑based)
                int upperLeftColumn = 2;         // Column C (zero‑based)
                int upperLeftRowOffset = 5;      // 5 pixels down from the top of row 3
                int upperLeftColumnOffset = 10;  // 10 pixels right from the left of column C
                int shapeHeight = 80;            // 80 pixels tall
                int shapeWidth = 250;            // 250 pixels wide

                // Use AddAutoShape with AutoShapeType.Rectangle (correct API)
                Shape customTextShape = worksheet.Shapes.AddAutoShape(
                    AutoShapeType.Rectangle,
                    upperLeftRow,
                    upperLeftColumn,
                    upperLeftRowOffset,
                    upperLeftColumnOffset,
                    shapeHeight,
                    shapeWidth);

                // ------------------------------------------------------------
                // 3. Configure the shape's text
                // ------------------------------------------------------------
                customTextShape.Text = "Precise Custom Text in PDF";

                // ------------------------------------------------------------
                // 4. Save the workbook as a PDF with default options
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}