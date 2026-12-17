// Title: Generate printable HTML from an Excel workbook using Aspose.Cells for .NET with @media print CSS
// Common Searches: how to generate printable HTML from Excel using Aspose.Cells C# | add custom @media print stylesheet to Aspose.Cells HTML export in .NET | export Excel workbook to HTML and hide gridlines for printing with Aspose.Cells | use HtmlSaveOptions to create printable HTML version of a workbook in C# | inject print CSS into Aspose.Cells generated HTML file
// Tags: Aspose.Cells printable HTML export | C# HtmlSaveOptions custom print stylesheet | remove gridlines in Aspose.Cells HTML for print | apply @media print rules to Aspose.Cells output | page break styling in Aspose.Cells generated HTML

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample program creates a workbook, then uses Aspose.Cells HtmlSaveOptions to save it as standard HTML and as a printable HTML file. For the printable version it injects a <style> block containing @media print CSS that adjusts colors, hides gridlines and toolbar elements, adds page breaks, and sets page margins before writing the final HTML to disk.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create output directory
                string outputDirectory = Path.Combine(Directory.GetCurrentDirectory(), "Output");
                Directory.CreateDirectory(outputDirectory);

                // Generate a sample workbook
                Workbook workbook = CreateSampleWorkbook();

                // Export plain HTML
                string plainHtmlPath = Path.Combine(outputDirectory, "Workbook.html");
                ExportWorkbookToHtml(workbook, plainHtmlPath, false);

                // Export printable HTML with @media print CSS
                string printableHtmlPath = Path.Combine(outputDirectory, "Workbook_Printable.html");
                ExportWorkbookToHtml(workbook, printableHtmlPath, true);

                Console.WriteLine("Export completed successfully.");
                Console.WriteLine($"Plain HTML: {plainHtmlPath}");
                Console.WriteLine($"Printable HTML: {printableHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Category");
            ws.Cells["C1"].PutValue("Price");
            ws.Cells["D1"].PutValue("Quantity");
            ws.Cells["E1"].PutValue("Total");

            // Data rows
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue("Fruit");
            ws.Cells["C2"].PutValue(0.5);
            ws.Cells["D2"].PutValue(120);
            ws.Cells["E2"].Formula = "C2*D2";

            ws.Cells["A3"].PutValue("Bread");
            ws.Cells["B3"].PutValue("Bakery");
            ws.Cells["C3"].PutValue(1.2);
            ws.Cells["D3"].PutValue(80);
            ws.Cells["E3"].Formula = "C3*D3";

            ws.Cells["A4"].PutValue("Milk");
            ws.Cells["B4"].PutValue("Dairy");
            ws.Cells["C4"].PutValue(0.9);
            ws.Cells["D4"].PutValue(150);
            ws.Cells["E4"].Formula = "C4*D4";

            // Auto‑fit columns for better appearance
            ws.AutoFitColumns();

            // Show gridlines (property name in Aspose.Cells is IsGridlinesVisible)
            ws.IsGridlinesVisible = true;

            return wb;
        }

        /// <summary>
        /// Exports a workbook to an HTML file. If <paramref name="addPrintCss"/> is true,
        /// a @media print CSS block is injected to make the output printer‑friendly.
        /// </summary>
        private static void ExportWorkbookToHtml(Workbook workbook, string outputPath, bool addPrintCss)
        {
            try
            {
                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true,
                    ExportImagesAsBase64 = true
                };

                // Save to memory stream, then manipulate HTML
                using (MemoryStream htmlStream = new MemoryStream())
                {
                    workbook.Save(htmlStream, htmlOptions);
                    htmlStream.Position = 0;
                    string htmlContent = new StreamReader(htmlStream).ReadToEnd();

                    if (addPrintCss)
                    {
                        const string printableCss = @"
<style>
@media print {
    body { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .gridlines { display: none !important; }
    .aspose-toolbar, .aspose-navigation { display: none !important; }
    .aspose-sheet { page-break-after: always; }
    @page { margin: 1cm; }
}
</style>";

                        int headCloseIdx = htmlContent.IndexOf("</head>", StringComparison.OrdinalIgnoreCase);
                        if (headCloseIdx >= 0)
                        {
                            htmlContent = htmlContent.Insert(headCloseIdx, printableCss);
                        }
                        else
                        {
                            htmlContent = printableCss + htmlContent;
                        }
                    }

                    // Ensure the directory exists before writing
                    string dir = Path.GetDirectoryName(outputPath);
                    if (!Directory.Exists(dir))
                    {
                        Directory.CreateDirectory(dir);
                    }

                    File.WriteAllText(outputPath, htmlContent);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to export HTML to '{outputPath}': {ex.Message}");
                throw;
            }
        }
    }
}
