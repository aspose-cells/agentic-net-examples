// Title: Convert an HTML file to Excel (.xlsx) while preserving HTML page breaks as worksheet page breaks using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert HTML to XLSX keep original page breaks | how to import HTML page breaks as Excel worksheet page breaks with Aspose.Cells | C# command line tool to transform HTML file to Excel retaining pagination | load HTML into Aspose.Cells workbook and preserve horizontal page breaks
// Tags: HTML to XLSX conversion with pagination retention | Aspose.Cells load HTML into workbook | retain worksheet page breaks on import | C# command‑line HTML to Excel utility | save workbook as Xlsx preserving layout

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelWithPageBreaks
{
    // A C# console application that loads an HTML file into an Aspose.Cells Workbook, automatically maps any HTML page‑break elements to Excel worksheet page breaks, reports the break count per sheet, and saves the result as a .xlsx file.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source HTML file (required).
        /// args[1] - Path for the output Excel file (optional). If omitted, the output will be created in the same folder with the same name and .xlsx extension.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args == null || args.Length == 0)
                {
                    Console.WriteLine("Usage: HtmlToExcelWithPageBreaks <inputHtmlPath> [outputExcelPath]");
                    return;
                }

                string inputHtmlPath = args[0];
                if (!File.Exists(inputHtmlPath))
                {
                    Console.WriteLine($"Error: The file \"{inputHtmlPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputExcelPath;
                if (args.Length > 1 && !string.IsNullOrWhiteSpace(args[1]))
                {
                    outputExcelPath = args[1];
                }
                else
                {
                    string directory = Path.GetDirectoryName(inputHtmlPath) ?? string.Empty;
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputHtmlPath);
                    outputExcelPath = Path.Combine(directory, fileNameWithoutExt + ".xlsx");
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputExcelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the HTML file into a workbook
                Workbook workbook = new Workbook(inputHtmlPath);

                // Optional: Report imported page breaks (for demonstration)
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    int pageBreakCount = sheet.HorizontalPageBreaks.Count;
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {pageBreakCount} horizontal page break(s).");
                }

                // Save the workbook as an Excel file
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);

                Console.WriteLine($"HTML file \"{inputHtmlPath}\" successfully converted to Excel \"{outputExcelPath}\" with page breaks preserved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
