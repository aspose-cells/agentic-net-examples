// Title: Convert an Excel worksheet to a single self‑contained HTML file while preserving column widths using Aspose.Cells for .NET
// Common Searches: c# export specific worksheet to html with original column widths using aspose.cells | how to keep column width when saving excel as html in .net | aspose.cells htmlsaveoptions preserve column widths and embed images as base64 | generate single html file from excel with inline css column widths c# | export excel to html without external css file using aspose.cells
// Tags: Aspose.Cells HtmlSaveOptions preserve column widths | single HTML output with inline CSS from Excel | embed Excel images as Base64 in HTML export | export active worksheet only to HTML | set column width programmatically before HTML conversion

using System;
using System.IO;
using Aspose.Cells;

namespace ExportExcelToHtmlWithColumnWidths
{
    // The sample loads an Excel workbook, optionally adjusts column widths, configures HtmlSaveOptions to export only the active worksheet with grid lines, embed images as Base64, and keep CSS inline, then saves the result as a single self‑contained HTML file while retaining the original column widths.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Error: No input Excel file specified.");
                    Console.WriteLine("Usage: ExportExcelToHtmlWithColumnWidths.exe <inputExcelPath> [outputHtmlPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output HTML path
                string outputPath;
                if (args.Length >= 2)
                {
                    outputPath = args[1];
                }
                else
                {
                    string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                    outputPath = Path.Combine(directory, fileNameWithoutExt + ".html");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Optionally modify column widths for demonstration
                Worksheet ws = workbook.Worksheets[0];
                ws.Cells.SetColumnWidth(0, 20); // Column A
                ws.Cells.SetColumnWidth(1, 30); // Column B
                ws.Cells.SetColumnWidth(2, 15); // Column C

                // Display column widths in the console (verification)
                Console.WriteLine("Column widths (in characters) for the first worksheet:");
                for (int col = 0; col < 3; col++)
                {
                    double width = ws.Cells.GetColumnWidth(col);
                    Console.WriteLine($"  Column {(char)('A' + col)}: {width}");
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the active worksheet
                    ExportActiveWorksheetOnly = true,

                    // Keep grid lines visible (useful for visual verification)
                    ExportGridLines = true,

                    // Export images as Base64 strings so the HTML is self‑contained
                    ExportImagesAsBase64 = true,

                    // Do not split CSS into a separate file – keep everything in one HTML file
                    ExportWorksheetCSSSeparately = false
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Successfully exported \"{inputPath}\" to HTML.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                // Print full exception details – never hide failures
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
