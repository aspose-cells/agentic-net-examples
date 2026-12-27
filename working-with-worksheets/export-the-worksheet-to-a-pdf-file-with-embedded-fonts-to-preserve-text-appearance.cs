using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorksheetToPdfWithEmbeddedFonts
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PDF file
            const string outputPdfPath = "WorksheetWithEmbeddedFonts.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook and populate it with data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Add some text using a font that is not a standard PDF font.
                // This will force the font to be embedded.
                const string customFontName = "Arial Unicode MS";
                const int customFontSize = 14; // Font.Size expects an integer value

                // Create a style that uses the custom font.
                Style style = workbook.CreateStyle();
                style.Font.Name = customFontName;
                style.Font.Size = customFontSize;
                style.Font.IsBold = true;
                style.Font.Color = System.Drawing.Color.DarkBlue;

                // Apply the style to a range of cells.
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        Cell cell = sheet.Cells[row, col];
                        cell.PutValue($"R{row + 1}C{col + 1}");
                        cell.SetStyle(style);
                    }
                }

                // ------------------------------------------------------------
                // 2. Configure PDF save options to embed fonts.
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Embed standard Windows fonts (Arial Unicode MS will be embedded automatically).
                    EmbedStandardWindowsFonts = true,

                    // Keep one page per worksheet (useful for multi‑sheet workbooks).
                    OnePagePerSheet = true
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as PDF with the configured options.
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine("Workbook successfully exported to PDF with embedded fonts:");
                Console.WriteLine($"  Output file: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while exporting the worksheet to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}