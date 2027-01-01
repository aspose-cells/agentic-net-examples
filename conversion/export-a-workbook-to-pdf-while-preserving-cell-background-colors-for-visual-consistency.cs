// Title: Export an Excel workbook to PDF while preserving cell background colors using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to PDF keep cell fill colors | How to retain background shading when converting .xlsx to PDF with Aspose.Cells | C# PdfSaveOptions OnePagePerSheet preserve cell formatting in PDF | Create a sample workbook with colored cells and save as PDF using Aspose.Cells | Export workbook to PDF with exact layout and colors Aspose.Cells .NET
// Tags: Aspose.Cells PDF export preserve cell background | PdfSaveOptions OnePagePerSheet C# | Excel to PDF conversion with styling Aspose | Create workbook with colored cells Aspose.Cells | Save workbook as PDF maintaining formatting

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorkbookToPdf
{
    // The example loads an existing Excel file or generates a sample workbook with colored cells, configures PdfSaveOptions (including OnePagePerSheet), and saves the workbook as a PDF, ensuring that cell background colors and layout are retained in the exported document.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths
            string excelPath = "input.xlsx";
            string pdfPath = "output.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook or create a sample one if the file is missing
                if (File.Exists(excelPath))
                {
                    Console.WriteLine($"Loading workbook from \"{excelPath}\"...");
                    workbook = new Workbook(excelPath);
                }
                else
                {
                    Console.WriteLine($"File \"{excelPath}\" not found. Creating a sample workbook with colored cells.");
                    workbook = CreateSampleWorkbookWithColors();
                    workbook.Save(excelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{excelPath}\".");
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Preserve the exact layout on a single page per sheet (optional)
                    OnePagePerSheet = true
                    // RenderGridLines property does not exist for PdfSaveOptions; grid lines are rendered automatically when needed.
                };

                // Save the workbook as PDF
                Console.WriteLine($"Saving workbook to PDF \"{pdfPath}\"...");
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine("PDF export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbookWithColors()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Define some colors
            var colors = new[]
            {
                System.Drawing.Color.LightBlue,
                System.Drawing.Color.LightGreen,
                System.Drawing.Color.LightCoral,
                System.Drawing.Color.Khaki,
                System.Drawing.Color.Plum
            };

            // Populate cells with values and background colors
            for (int row = 0; row < colors.Length; row++)
            {
                for (int col = 0; col < colors.Length; col++)
                {
                    Cell cell = ws.Cells[row, col];
                    cell.PutValue($"R{row + 1}C{col + 1}");

                    // Create a style with a solid background color
                    Style style = wb.CreateStyle();
                    style.Pattern = BackgroundType.Solid;
                    style.ForegroundColor = colors[(row + col) % colors.Length];
                    cell.SetStyle(style);
                }
            }

            // Adjust column widths for better appearance
            ws.AutoFitColumns();

            return wb;
        }
    }
}
