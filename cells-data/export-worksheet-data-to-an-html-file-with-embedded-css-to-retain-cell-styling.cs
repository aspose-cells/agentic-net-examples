using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using System.Drawing;

namespace ExportWorksheetToHtmlWithEmbeddedCss
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file. Change this to an existing file or keep it empty to use a generated workbook.
            string inputPath = "SampleData.xlsx";

            // Path to the output HTML file.
            string outputPath = "WorksheetExport.html";

            try
            {
                Workbook workbook;

                // Load an existing workbook if the file exists; otherwise create a sample workbook.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    Console.WriteLine("Created a sample workbook in memory.");
                }

                // Configure HTML save options to embed CSS directly into the HTML file.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // When false, CSS is written inside a <style> tag in the HTML instead of a separate .css file.
                    ExportWorksheetCSSSeparately = false,

                    // Export images (e.g., charts, shapes) as Base64 strings so the HTML is fully self‑contained.
                    ExportImagesAsBase64 = true,

                    // Keep grid lines visible – optional, but often desired for a faithful visual copy.
                    ExportGridLines = true,

                    // Export the entire workbook; set to true if you only need the active sheet.
                    ExportActiveWorksheetOnly = false
                };

                // Save the workbook as HTML with the configured options.
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Worksheet exported successfully to \"{outputPath}\" with embedded CSS.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a simple workbook with a few styled cells for demonstration purposes.
        /// </summary>
        /// <returns>A Workbook instance populated with sample data and styling.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Price");
            cells["D1"].PutValue("Total");

            // Sample data rows
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(10);
            cells["C2"].PutValue(0.5);
            cells["D2"].Formula = "=B2*C2";

            cells["A3"].PutValue("Banana");
            cells["B3"].PutValue(8);
            cells["C3"].PutValue(0.3);
            cells["D3"].Formula = "=B3*C3";

            cells["A4"].PutValue("Cherry");
            cells["B4"].PutValue(15);
            cells["C4"].PutValue(0.8);
            cells["D4"].Formula = "=B4*C4";

            // Total sum row
            cells["C5"].PutValue("Grand Total:");
            cells["D5"].Formula = "=SUM(D2:D4)";

            // Apply some basic styling to the header
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            headerStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

            for (int col = 0; col < 4; col++)
            {
                cells[0, col].SetStyle(headerStyle);
            }

            // Apply border style to data range
            Style dataStyle = wb.CreateStyle();
            dataStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            dataStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            dataStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            dataStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

            for (int row = 1; row <= 4; row++)
            {
                for (int col = 0; col < 4; col++)
                {
                    cells[row, col].SetStyle(dataStyle);
                }
            }

            // Auto‑fit columns for better appearance
            ws.AutoFitColumns();

            // Calculate formulas so that the HTML contains the computed values.
            wb.CalculateFormula();

            return wb;
        }
    }
}