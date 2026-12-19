// Title: Save an Excel workbook as HTML with original cell styles and a fallback font using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export workbook to HTML preserving cell formatting | How to set a default fallback font in Aspose.Cells HTML export | Save Excel as self‑contained HTML with embedded Base64 images using Aspose.Cells | Include grid lines when converting Excel to HTML with Aspose.Cells .NET | Create a styled sample workbook and export to HTML with Aspose.Cells
// Tags: HtmlSaveOptions ExportGridLines | HtmlSaveOptions ExportImagesAsBase64 | HtmlSaveOptions DefaultFontName | Aspose.Cells Excel to HTML conversion | preserve cell styles in HTML export | fallback font for missing fonts Aspose.Cells | self-contained HTML output Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExportDemo
{
    // The example loads an existing workbook or creates a sample one with styled cells, configures HtmlSaveOptions to export grid lines, embed images as Base64, and specify a default fallback font (Arial) for unavailable fonts, then saves the workbook as an HTML file while preserving the original cell styles.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define input and output paths
                string inputPath = "input.xlsx";
                string outputPath = "output.html";

                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one with styled cells
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\".");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export grid lines to keep the visual layout similar to Excel
                    ExportGridLines = true,

                    // Embed images as Base64 strings so the HTML is self‑contained
                    ExportImagesAsBase64 = true,

                    // When a font used in the workbook is not available on the client,
                    // fall back to this default font
                    DefaultFontName = "Arial"
                };

                // Save the workbook as HTML
                Console.WriteLine($"Saving workbook to HTML file \"{outputPath}\" with style preservation.");
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine("HTML export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the HTML export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance populated with styled data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row with bold font and background color
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Price");
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.Font.Size = 12;
            headerStyle.Font.Color = System.Drawing.Color.White;
            headerStyle.ForegroundColor = System.Drawing.Color.DarkBlue;
            headerStyle.Pattern = BackgroundType.Solid;
            cells["A1"].SetStyle(headerStyle);
            cells["B1"].SetStyle(headerStyle);

            // Data rows with different fonts and borders
            cells["A2"].PutValue("Widget");
            cells["B2"].PutValue(19.99);
            Style dataStyle1 = wb.CreateStyle();
            dataStyle1.Font.Name = "Times New Roman";
            dataStyle1.Font.Size = 11;
            dataStyle1.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            dataStyle1.Borders[BorderType.BottomBorder].Color = System.Drawing.Color.Gray;
            cells["A2"].SetStyle(dataStyle1);
            cells["B2"].SetStyle(dataStyle1);

            cells["A3"].PutValue("Gadget");
            cells["B3"].PutValue(29.49);
            Style dataStyle2 = wb.CreateStyle();
            dataStyle2.Font.Name = "Calibri";
            dataStyle2.Font.Size = 11;
            dataStyle2.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Dashed;
            dataStyle2.Borders[BorderType.BottomBorder].Color = System.Drawing.Color.LightGray;
            cells["A3"].SetStyle(dataStyle2);
            cells["B3"].SetStyle(dataStyle2);

            // Apply autofit to rows for better appearance
            ws.AutoFitRow(0);
            ws.AutoFitRow(1);
            ws.AutoFitRow(2);

            return wb;
        }
    }
}
