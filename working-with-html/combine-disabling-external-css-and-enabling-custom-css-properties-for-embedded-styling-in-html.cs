using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsHtmlExportDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with some data and formatting
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");
                cells["D1"].PutValue("Total");

                // Sample data rows
                string[] products = { "Apple", "Banana", "Cherry", "Date" };
                double[] quantities = { 10, 20, 15, 5 };
                double[] prices = { 1.2, 0.8, 2.5, 3.0 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(quantities[i]);
                    cells[$"C{row}"].PutValue(prices[i]);
                    cells[$"D{row}"].Formula = $"=B{row}*C{row}";
                }

                // Add a total row with a custom style (to demonstrate custom CSS)
                int totalRow = products.Length + 3;
                cells[$"C{totalRow}"].PutValue("Grand Total:");
                cells[$"D{totalRow}"].Formula = $"=SUM(D2:D{totalRow - 1})";

                // Apply a custom style to the total row
                Style totalStyle = workbook.CreateStyle();
                totalStyle.Font.IsBold = true;
                totalStyle.ForegroundColor = Color.LightYellow;
                totalStyle.Pattern = BackgroundType.Solid;
                StyleFlag flag = new StyleFlag { FontBold = true, CellShading = true };
                cells[$"C{totalRow}"].SetStyle(totalStyle, flag);
                cells[$"D{totalRow}"].SetStyle(totalStyle, flag);

                // Recalculate formulas so that totals are up‑to‑date
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Configure HtmlSaveOptions
                //    - Disable external CSS (embed CSS directly in the HTML)
                //    - Keep default handling of custom CSS properties
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // When true, CSS is written to a separate .css file.
                    // Setting it to false embeds the CSS into the <style> tag.
                    ExportWorksheetCSSSeparately = false,

                    // Optional: keep grid lines for visual clarity
                    ExportGridLines = true,

                    // Optional: set a page title
                    PageTitle = "Sample Workbook Export"
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as HTML using the configured options
                // -----------------------------------------------------------------
                string outputHtmlPath = Path.Combine(Environment.CurrentDirectory, "WorkbookExport.html");
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"HTML file successfully saved to: {outputHtmlPath}");

                // -----------------------------------------------------------------
                // 4. Verify that the HTML file contains embedded CSS by reading a snippet
                // -----------------------------------------------------------------
                if (File.Exists(outputHtmlPath))
                {
                    string htmlContent = File.ReadAllText(outputHtmlPath);
                    Console.WriteLine("\n--- First 500 characters of generated HTML ---");
                    Console.WriteLine(htmlContent.Substring(0, Math.Min(500, htmlContent.Length)));
                    Console.WriteLine("\n--- End of snippet ---");
                }
                else
                {
                    Console.Error.WriteLine("Failed to locate the generated HTML file.");
                }

                // Indicate completion
                Console.WriteLine("\nDemo completed. Open the HTML file in a browser to view the result.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here – no failures are hidden.
                Console.Error.WriteLine("An error occurred during the HTML export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}