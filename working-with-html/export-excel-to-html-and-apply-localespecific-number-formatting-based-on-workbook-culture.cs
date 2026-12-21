// Title: Export Excel to HTML with culture‑aware number formatting using Aspose.Cells for .NET
// Common Searches: Aspose.Cells export Excel to HTML with French locale number formatting in C# | How to set workbook CultureInfo for HTML output using Aspose.Cells .NET | C# generate HTML from Excel that uses commas as decimal separators | Apply custom numeric style that respects locale when saving workbook as HTML with Aspose.Cells | Export only the active worksheet to HTML while preserving grid lines in .NET
// Tags: Aspose.Cells HTML export with CultureInfo | locale‑aware numeric formatting in HTML output | export active worksheet only Aspose.Cells | custom number style respecting locale | grid lines export Aspose.Cells HTML

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlLocaleExport
{
    // The example loads or creates an Excel workbook, sets its CultureInfo (e.g., fr-FR) so numbers use locale‑specific separators, applies a custom numeric style, configures HtmlSaveOptions to include grid lines and export only the active sheet, and saves the result as an HTML file where numeric values are formatted according to the selected locale.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output paths
            string inputPath = "SampleData.xlsx";
            string outputPath = "SampleData.html";

            try
            {
                // Load or create the workbook
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Set workbook culture (e.g., French uses commas as decimal separators)
                string locale = "fr-FR";
                workbook.Settings.CultureInfo = new CultureInfo(locale);
                Console.WriteLine($"Workbook culture set to \"{locale}\".");

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export grid lines for visual similarity with Excel
                    ExportGridLines = true,
                    // Export only the active worksheet (change as needed)
                    ExportActiveWorksheetOnly = true
                };

                // Save the workbook as HTML
                Console.WriteLine($"Saving workbook as HTML to \"{outputPath}\"...");
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine("Export completed successfully.");

                Console.WriteLine($"Open \"{outputPath}\" in a browser. Numbers should be formatted according to the \"{locale}\" locale (e.g., using commas as decimal separators).");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Quantity");
            cells["C1"].PutValue("Unit Price");
            cells["D1"].PutValue("Total");

            // Sample rows
            cells["A2"].PutValue("Apples");
            cells["B2"].PutValue(150);
            cells["C2"].PutValue(0.75);
            cells["D2"].Formula = "B2*C2";

            cells["A3"].PutValue("Bananas");
            cells["B3"].PutValue(200);
            cells["C3"].PutValue(0.55);
            cells["D3"].Formula = "B3*C3";

            // Create a numeric style with two decimal places
            Style priceStyle = wb.CreateStyle();
            priceStyle.Number = 2; // Two decimal places
            priceStyle.Custom = "#,##0.00"; // Custom format that respects locale

            // Apply the style to price and total columns
            cells["C2:C3"].SetStyle(priceStyle);
            cells["D2:D3"].SetStyle(priceStyle);

            // Auto‑fit all columns for better appearance
            ws.AutoFitColumns();

            return wb;
        }
    }
}
