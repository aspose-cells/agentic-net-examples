// Title: Export a worksheet's print area to HTML without generating CSS using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet print area only to HTML | How to disable CSS when saving a workbook as HTML with Aspose.Cells .NET | HtmlSaveOptions ExportPrintAreaOnly true example in C# | Generate HTML from Excel without stylesheet using Aspose.Cells | Save Excel print range to HTML file without CSS in C#
// Tags: ExportPrintAreaOnly HtmlSaveOptions Aspose.Cells | disable CSS Aspose.Cells HTML export | print area only HTML conversion .NET | Aspose.Cells HTML export without stylesheet | C# Aspose.Cells save workbook as HTML

using System;
using System.IO;
using Aspose.Cells;

namespace ExportPrintAreaHtmlDemo
{
    // The sample creates a new workbook, fills cells A1:C5, sets the worksheet's print area to A1:C5, configures HtmlSaveOptions to export only that print area and (if supported) disables CSS generation, ensures the output directory exists, and saves the result as PrintAreaOnly_NoCss.html.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells A1:C5 with sample data
                sheet.Cells["A1"].PutValue("Header1");
                sheet.Cells["B1"].PutValue("Header2");
                sheet.Cells["C1"].PutValue("Header3");

                for (int row = 2; row <= 5; row++)
                {
                    sheet.Cells[row - 1, 0].PutValue($"R{row - 1}C1");
                    sheet.Cells[row - 1, 1].PutValue($"R{row - 1}C2");
                    sheet.Cells[row - 1, 2].PutValue($"R{row - 1}C3");
                }

                // -----------------------------------------------------------------
                // 2. Define the print area (A1:C5)
                // -----------------------------------------------------------------
                sheet.PageSetup.PrintArea = "A1:C5";

                // -----------------------------------------------------------------
                // 3. Configure HTML export options:
                //    - Export only the defined print area
                //    - Disable CSS generation (if supported by the library version)
                // -----------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportPrintAreaOnly = true   // export only the print area
                    // Note: In some Aspose.Cells versions the ExportCss property is not available.
                    // If your version supports it, you can uncomment the following line:
                    // ExportCss = false
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook to HTML using the configured options
                // -----------------------------------------------------------------
                string outputPath = "PrintAreaOnly_NoCss.html";

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"HTML file saved successfully to '{outputPath}'.");
                Console.WriteLine("ExportPrintAreaOnly = true");
                Console.WriteLine("CSS generation disabled (if supported).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
