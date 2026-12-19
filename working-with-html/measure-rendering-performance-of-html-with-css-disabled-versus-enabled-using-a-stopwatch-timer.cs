// Title: Benchmark Aspose.Cells HTML export speed with CSS enabled versus disabled using C# Stopwatch
// Common Searches: c# benchmark Aspose.Cells HTML export with external CSS vs inline styles | measure rendering time of Aspose.Cells HTMLSaveOptions when ExportWorksheetCSSSeparately is true | how to compare Aspose.Cells HTML generation performance with CSS enabled and disabled | using Stopwatch to time Aspose.Cells HTML output for CSS enabled and disabled options
// Tags: Aspose.Cells HTML export performance benchmark | ExportWorksheetCSSSeparately timing C# | HTMLSaveOptions CSS enabled vs disabled | C# Stopwatch measuring Aspose.Cells rendering | external CSS versus inline styles Aspose.Cells HTML

using System;
using System.Diagnostics;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlRenderingPerformance
{
    // The sample creates a workbook, then saves it to HTML twice—once with ExportWorksheetCSSSeparately set to true (external CSS file) and once with it set to false (inline styles only). A Stopwatch records the elapsed milliseconds for each save, and the timings are printed to the console for performance comparison.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the generated HTML files will be saved
            const string outputFolder = "HtmlPerformanceOutput";
            System.IO.Directory.CreateDirectory(outputFolder);

            // Create a sample workbook with some data to render
            Workbook workbook = CreateSampleWorkbook();

            // -----------------------------------------------------------------
            // 1. Render HTML with CSS enabled (external CSS file)
            // -----------------------------------------------------------------
            HtmlSaveOptions cssEnabledOptions = new HtmlSaveOptions
            {
                // Export CSS to a separate file – this is considered “CSS enabled”
                ExportWorksheetCSSSeparately = true,
                // Keep other options at defaults for a fair comparison
                ExportImagesAsBase64 = false,
                ExportActiveWorksheetOnly = true
            };

            string enabledHtmlPath = System.IO.Path.Combine(outputFolder, "Workbook_WithCss.html");
            Stopwatch swEnabled = Stopwatch.StartNew();
            try
            {
                workbook.Save(enabledHtmlPath, cssEnabledOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while saving HTML with CSS enabled: {ex.Message}");
                return;
            }
            swEnabled.Stop();
            Console.WriteLine($"HTML with CSS enabled saved to: {enabledHtmlPath}");
            Console.WriteLine($"Rendering time (CSS enabled): {swEnabled.ElapsedMilliseconds} ms");

            // -----------------------------------------------------------------
            // 2. Render HTML with CSS disabled (inline styles only)
            // -----------------------------------------------------------------
            HtmlSaveOptions cssDisabledOptions = new HtmlSaveOptions
            {
                // Do NOT export CSS separately – styles are written inline
                ExportWorksheetCSSSeparately = false,
                ExportImagesAsBase64 = false,
                ExportActiveWorksheetOnly = true
            };

            string disabledHtmlPath = System.IO.Path.Combine(outputFolder, "Workbook_WithoutCss.html");
            Stopwatch swDisabled = Stopwatch.StartNew();
            try
            {
                workbook.Save(disabledHtmlPath, cssDisabledOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while saving HTML with CSS disabled: {ex.Message}");
                return;
            }
            swDisabled.Stop();
            Console.WriteLine($"HTML with CSS disabled saved to: {disabledHtmlPath}");
            Console.WriteLine($"Rendering time (CSS disabled): {swDisabled.ElapsedMilliseconds} ms");

            // -----------------------------------------------------------------
            // Summary
            // -----------------------------------------------------------------
            Console.WriteLine();
            Console.WriteLine("Performance Summary:");
            Console.WriteLine($"- CSS Enabled  : {swEnabled.ElapsedMilliseconds} ms");
            Console.WriteLine($"- CSS Disabled : {swDisabled.ElapsedMilliseconds} ms");
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }

        /// <returns>A Workbook instance with data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate header
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Category");
            ws.Cells["C1"].PutValue("Price");
            ws.Cells["D1"].PutValue("Quantity");
            ws.Cells["E1"].PutValue("Total");

            // Sample rows
            string[,] data = new string[,]
            {
                { "Laptop", "Electronics", "1200", "5" },
                { "Desk", "Furniture", "350", "12" },
                { "Pen", "Stationery", "2", "200" },
                { "Coffee", "Beverage", "8", "50" },
                { "Book", "Education", "15", "30" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                int row = i + 2; // start from row 2 (A2)
                ws.Cells[row, 0].PutValue(data[i, 0]);
                ws.Cells[row, 1].PutValue(data[i, 1]);
                ws.Cells[row, 2].PutValue(Convert.ToDouble(data[i, 2]));
                ws.Cells[row, 3].PutValue(Convert.ToInt32(data[i, 3]));
                // Formula for total = Price * Quantity
                ws.Cells[row, 4].Formula = $"C{row + 1}*D{row + 1}";
            }

            // Auto‑fit columns for better HTML layout
            ws.AutoFitColumns();

            // Apply a simple style to header row
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange("A1:E1").ApplyStyle(headerStyle, new StyleFlag { FontBold = true, CellShading = true });

            return wb;
        }
    }
}
