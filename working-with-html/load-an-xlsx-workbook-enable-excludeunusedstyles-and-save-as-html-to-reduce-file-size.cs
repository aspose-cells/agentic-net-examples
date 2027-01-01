// Title: Generate lightweight HTML from an XLSX workbook by excluding unused styles with Aspose.Cells for .NET
// Common Searches: how to save an Excel workbook as HTML without unused styles using Aspose.Cells C# | Aspose.Cells export active worksheet to HTML with ExcludeUnusedStyles option | reduce HTML file size when converting XLSX to HTML in .NET | remove unused cell styles before converting Excel to HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions to omit grid lines and unused styles in C#
// Tags: Aspose.Cells HtmlSaveOptions ExcludeUnusedStyles | export active worksheet to HTML Aspose.Cells | remove unused styles workbook .NET | optimize HTML output size from Excel | convert XLSX to HTML without grid lines | C# lightweight HTML export Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example loads an XLSX workbook, optionally removes its unused styles, configures HtmlSaveOptions to exclude unused styles, export only the active worksheet, omit grid lines, and use UTF-8 encoding, then saves the workbook as a compact HTML file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            try
            {
                // Load the XLSX workbook
                Workbook workbook = new Workbook(inputPath);

                // Optional: remove unused styles from the workbook itself
                // This can further reduce the size of the generated HTML.
                workbook.RemoveUnusedStyles();

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Exclude styles that are not used in the workbook.
                    ExcludeUnusedStyles = true,

                    // Export only the active worksheet to keep the HTML lightweight.
                    ExportActiveWorksheetOnly = true,

                    // Do not export grid lines (optional, reduces size).
                    ExportGridLines = false,

                    // Use UTF-8 encoding (default, but set explicitly for clarity).
                    Encoding = System.Text.Encoding.UTF8
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully converted to HTML.\nInput:  {inputPath}\nOutput: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the conversion process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
