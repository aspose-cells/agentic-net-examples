// Title: Generate HTML from an Excel workbook with worksheet headings and prefixed table CSS using Aspose.Cells for .NET
// Common Searches: how to export Excel to HTML with row and column headings using Aspose.Cells C# | Aspose.Cells HtmlSaveOptions set TableCssId to avoid CSS conflicts | C# example for including worksheet headers in HTML output with Aspose.Cells | customize CSS class prefix for tables when converting XLSX to HTML in .NET | save workbook as HTML with ExportHeadings enabled in Aspose.Cells
// Tags: HtmlSaveOptions ExportHeadings Aspose.Cells | TableCssId custom CSS prefix Aspose.Cells | Excel to HTML conversion with worksheet headings | C# Aspose.Cells HTML export settings | prevent CSS collisions in Aspose.Cells HTML output

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample loads an existing workbook (or creates one if missing), configures HtmlSaveOptions to include row and column headings and to prefix generated table CSS classes with a custom ID, then saves the workbook as an HTML file while logging the applied settings and handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            try
            {
                // Load existing workbook or create a sample one if the file is missing
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                else
                {
                    Console.WriteLine($"Input file '{inputPath}' not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to '{inputPath}'.");
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Include row/column headings in the HTML output
                    ExportHeadings = true,

                    // Prefix generated table CSS classes to avoid style collisions
                    TableCssId = "MyTable"
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully exported to HTML at '{outputPath}'.");
                Console.WriteLine("HTML export settings:");
                Console.WriteLine($"  ExportHeadings = {htmlOptions.ExportHeadings}");
                Console.WriteLine($"  TableCssId = \"{htmlOptions.TableCssId}\"");
            }
            catch (Exception ex)
            {
                // Report any errors without suppressing them
                Console.WriteLine("An error occurred during the HTML export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Add header row
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Category");
            cells["C1"].PutValue("Price");

            // Add some sample data
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue("Fruit");
            cells["C2"].PutValue(1.20);

            cells["A3"].PutValue("Carrot");
            cells["B3"].PutValue("Vegetable");
            cells["C3"].PutValue(0.80);

            cells["A4"].PutValue("Bread");
            cells["B4"].PutValue("Bakery");
            cells["C4"].PutValue(2.50);

            // Format the header row for better visual distinction
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            cells.CreateRange("A1:C1").SetStyle(headerStyle);

            return wb;
        }
    }
}
