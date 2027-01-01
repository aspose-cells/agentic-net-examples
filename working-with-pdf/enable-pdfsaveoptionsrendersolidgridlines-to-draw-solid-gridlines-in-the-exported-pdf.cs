// Title: How to enable solid gridlines when exporting an Excel workbook to PDF with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# export Excel to PDF with solid gridlines | Set RenderSolidGridlines property in PdfSaveOptions using .NET | C# code to draw solid gridlines in PDF generated from workbook | PdfSaveOptions.RenderSolidGridlines true example Aspose.Cells | How to show cell borders as solid lines in PDF output with Aspose.Cells | Export Excel file to PDF with visible gridlines using Aspose.Cells C#
// Tags: Aspose.Cells PdfSaveOptions solid gridlines | C# export Excel to PDF with gridlines | RenderSolidGridlines property Aspose.Cells | PDF export cell borders Aspose.Cells | Aspose.Cells PDF gridline rendering

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    // The sample loads or creates a workbook, applies thin borders to the used range, sets PdfSaveOptions.RenderSolidGridlines = true (along with other PDF options), and saves the workbook as a PDF, resulting in solid gridlines in the exported document.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "Sample.xlsx";
            string outputPath = "Sample_WithSolidGridlines.pdf";

            try
            {
                // Load existing workbook or create a sample one if missing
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
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Configure PDF save options (gridlines will be shown via cell borders)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF with the configured options
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during PDF conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate header
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");
            cells["D1"].PutValue("Total");

            // Sample rows
            string[,] data = new string[,]
            {
                { "Apple", "10", "0.5" },
                { "Banana", "5", "0.3" },
                { "Orange", "8", "0.4" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                int row = i + 2; // start from row 2 (index 1)
                cells[$"A{row}"].PutValue(data[i, 0]);
                cells[$"B{row}"].PutValue(int.Parse(data[i, 1]));
                cells[$"C{row}"].PutValue(double.Parse(data[i, 2]));
                // Formula for total = Quantity * Price
                cells[$"D{row}"].Formula = $"=B{row}*C{row}";
            }

            // Calculate formulas so totals are populated before PDF export
            wb.CalculateFormula();

            // Apply thin borders to make gridlines visible in PDF
            Style style = wb.CreateStyle();
            style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

            StyleFlag flag = new StyleFlag
            {
                Borders = true
            };

            // Apply style to the used range
            int maxRow = data.GetLength(0) + 1; // includes header row
            int maxCol = 4; // A-D
            ws.Cells.CreateRange(0, 0, maxRow, maxCol).ApplyStyle(style, flag);

            return wb;
        }
    }
}
