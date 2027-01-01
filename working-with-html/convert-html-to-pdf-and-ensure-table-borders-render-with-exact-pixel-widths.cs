using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfConverter
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToPdfConverter <inputHtmlPath> <outputPdfPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputPdfPath = args[1];

            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found: {inputHtmlPath}");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the HTML file into a Workbook.
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);
                Console.WriteLine("HTML file loaded successfully.");

                // -----------------------------------------------------------------
                // 2. Ensure table borders have a consistent thickness.
                // -----------------------------------------------------------------
                const CellBorderType desiredBorder = CellBorderType.Thick;
                Color borderColor = Color.Black;

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];
                            Style style = cell.GetStyle();

                            // Determine if the cell already has any border set
                            bool hasBorder =
                                style.Borders[BorderType.TopBorder].LineStyle != CellBorderType.None ||
                                style.Borders[BorderType.BottomBorder].LineStyle != CellBorderType.None ||
                                style.Borders[BorderType.LeftBorder].LineStyle != CellBorderType.None ||
                                style.Borders[BorderType.RightBorder].LineStyle != CellBorderType.None;

                            if (hasBorder)
                            {
                                style.SetBorder(BorderType.TopBorder, desiredBorder, borderColor);
                                style.SetBorder(BorderType.BottomBorder, desiredBorder, borderColor);
                                style.SetBorder(BorderType.LeftBorder, desiredBorder, borderColor);
                                style.SetBorder(BorderType.RightBorder, desiredBorder, borderColor);
                                cell.SetStyle(style);
                            }
                        }
                    }
                }

                Console.WriteLine("Table borders have been normalized to a thick style.");

                // -----------------------------------------------------------------
                // 3. Configure PDF save options.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Use PDF/A‑1b compliance for broad compatibility.
                    Compliance = PdfCompliance.PdfA1b,

                    // Render each worksheet on a separate page.
                    OnePagePerSheet = true
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF.
                // -----------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}