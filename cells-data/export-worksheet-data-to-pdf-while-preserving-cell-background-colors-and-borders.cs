using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

namespace ExportWorksheetToPdf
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
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Optional: set PDF compliance (e.g., PDF/A-1b) if required
                    // Compliance = PdfCompliance.PdfA1b,

                    // Optional: one page per sheet (set to false to allow multi‑sheet pagination)
                    OnePagePerSheet = false
                };

                // Export the workbook (first worksheet) to PDF
                Console.WriteLine($"Saving workbook to PDF \"{outputPath}\"...");
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with colored cells and visible borders to demonstrate PDF export.
        /// </summary>
        /// <returns>A Workbook instance containing sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            // Initialize a new workbook and get the first worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some data
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(1.20);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(0.80);
            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(2.50);

            // Apply background color and border style to header row
            Style headerStyle = wb.CreateStyle();
            headerStyle.ForegroundColor = Color.LightBlue;
            headerStyle.Pattern = BackgroundType.Solid;
            ApplyBorderToStyle(headerStyle, CellBorderType.Thin, Color.Black);
            ws.Cells["A1"].SetStyle(headerStyle);
            ws.Cells["B1"].SetStyle(headerStyle);

            // Apply alternating row colors and borders
            for (int row = 2; row <= 4; row++)
            {
                Style rowStyle = wb.CreateStyle();

                // Alternate background colors
                rowStyle.ForegroundColor = (row % 2 == 0) ? Color.LightYellow : Color.LightGreen;
                rowStyle.Pattern = BackgroundType.Solid;

                // Apply borders
                ApplyBorderToStyle(rowStyle, CellBorderType.Thin, Color.DarkGray);

                ws.Cells[$"A{row}"].SetStyle(rowStyle);
                ws.Cells[$"B{row}"].SetStyle(rowStyle);
            }

            // Auto-fit columns for better appearance
            ws.AutoFitColumns();

            return wb;
        }

        /// <summary>
        /// Helper method to apply the same border to all sides of a style.
        /// </summary>
        /// <param name="style">The Style object to modify.</param>
        /// <param name="borderType">The thickness/style of the border.</param>
        /// <param name="color">The color of the border.</param>
        private static void ApplyBorderToStyle(Style style, CellBorderType borderType, Color color)
        {
            style.Borders[BorderType.TopBorder].LineStyle = borderType;
            style.Borders[BorderType.BottomBorder].LineStyle = borderType;
            style.Borders[BorderType.LeftBorder].LineStyle = borderType;
            style.Borders[BorderType.RightBorder].LineStyle = borderType;

            style.Borders[BorderType.TopBorder].Color = color;
            style.Borders[BorderType.BottomBorder].Color = color;
            style.Borders[BorderType.LeftBorder].Color = color;
            style.Borders[BorderType.RightBorder].Color = color;
        }
    }
}