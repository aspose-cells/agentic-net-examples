using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExportDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare output folder
                string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "HtmlExport");
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook with two worksheets
                Workbook workbook = new Workbook();

                // First worksheet (existing default sheet)
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Products";

                // Add second worksheet and obtain its reference
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Summary";

                // Populate first worksheet with sample data
                sheet1.Cells["A1"].PutValue("Item");
                sheet1.Cells["B1"].PutValue("Quantity");
                sheet1.Cells["C1"].PutValue("Price");

                sheet1.Cells["A2"].PutValue("Apple");
                sheet1.Cells["B2"].PutValue(10);
                sheet1.Cells["C2"].PutValue(1.25);

                sheet1.Cells["A3"].PutValue("Banana");
                sheet1.Cells["B3"].PutValue(20);
                sheet1.Cells["C3"].PutValue(0.75);

                // Apply a uniform thin border to the range A1:C3
                Style borderStyle = workbook.CreateStyle();
                borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                // Define the range to which the style will be applied
                CellArea area = CellArea.CreateCellArea("A1", "C3");
                int startRow = area.StartRow;
                int startColumn = area.StartColumn;
                int rowCount = area.EndRow - area.StartRow + 1;
                int columnCount = area.EndColumn - area.StartColumn + 1;

                // Create a range object and apply the style
                Aspose.Cells.Range range = sheet1.Cells.CreateRange(startRow, startColumn, rowCount, columnCount);
                range.ApplyStyle(borderStyle, new StyleFlag { All = true });

                // Populate second worksheet with formulas
                sheet2.Cells["A1"].PutValue("Total Items");
                sheet2.Cells["B1"].Formula = "=SUM(Products!B2:B3)";
                sheet2.Cells["A2"].PutValue("Total Cost");
                sheet2.Cells["B2"].Formula = "=SUMPRODUCT(Products!B2:B3,Products!C2:C3)";

                // Recalculate formulas so that HTML will contain evaluated values
                workbook.CalculateFormula();

                // Configure HtmlSaveOptions
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export each worksheet's CSS into a separate file
                    ExportWorksheetCSSSeparately = true,

                    // Do not embed images as Base64 – they will be saved as separate image files
                    ExportImagesAsBase64 = false,

                    // Export grid lines (optional, just to make the output clearer)
                    ExportGridLines = true,

                    // Merge similar border styles to reduce CSS duplication
                    ExportSimilarBorderStyle = true
                };

                // Save the workbook as HTML
                string htmlPath = Path.Combine(outputDir, "Workbook.html");
                workbook.Save(htmlPath, htmlOptions);

                Console.WriteLine("HTML export completed.");
                Console.WriteLine($"Main HTML file: {htmlPath}");

                // List generated CSS files
                Console.WriteLine("Generated CSS files:");
                foreach (string cssFile in Directory.GetFiles(outputDir, "*.css"))
                {
                    Console.WriteLine($" - {Path.GetFileName(cssFile)} (size: {new FileInfo(cssFile).Length} bytes)");
                }

                // List generated image files (if any)
                Console.WriteLine("Generated image files:");
                foreach (string imgFile in Directory.GetFiles(outputDir, "*.*", SearchOption.TopDirectoryOnly))
                {
                    string ext = Path.GetExtension(imgFile).ToLowerInvariant();
                    if (ext == ".png" || ext == ".jpg" || ext == ".jpeg" || ext == ".gif")
                    {
                        Console.WriteLine($" - {Path.GetFileName(imgFile)} (size: {new FileInfo(imgFile).Length} bytes)");
                    }
                }

                // Simple verification: read one of the CSS files and output a snippet
                string[] cssFiles = Directory.GetFiles(outputDir, "*.css");
                if (cssFiles.Length > 0)
                {
                    string sampleCss = File.ReadAllText(cssFiles[0]);
                    Console.WriteLine();
                    Console.WriteLine($"--- Begin snippet of '{Path.GetFileName(cssFiles[0])}' ---");
                    Console.WriteLine(sampleCss.Length > 500 ? sampleCss.Substring(0, 500) + "..." : sampleCss);
                    Console.WriteLine($"--- End snippet ---");
                }

                // Note to the user:
                Console.WriteLine();
                Console.WriteLine("To evaluate rendering across browsers, open the generated HTML file in Chrome, Firefox, Edge, and Safari.");
                Console.WriteLine("Observe that the CSS is loaded from separate files and that borders with identical styles are merged,");
                Console.WriteLine("which should result in consistent visual appearance across the browsers.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the HTML export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}