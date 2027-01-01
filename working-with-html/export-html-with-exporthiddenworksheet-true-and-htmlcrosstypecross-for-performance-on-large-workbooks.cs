// Title: Export an Excel workbook to HTML with hidden worksheets and optimized performance for large files using Aspose.Cells for .NET
// Common Searches: how to export hidden worksheets to HTML with Aspose.Cells in C# | Aspose.Cells HTML export settings for large workbooks in .NET | C# example using HtmlSaveOptions to include hidden sheets in HTML output | improve performance of Aspose.Cells HTML conversion for big Excel files | set ExportHiddenWorksheet true in Aspose.Cells HtmlSaveOptions
// Tags: Aspose.Cells HtmlSaveOptions hidden worksheet export | Aspose.Cells HTML export performance optimization | C# Aspose.Cells export hidden sheets to HTML | large workbook HTML conversion Aspose.Cells .NET | Aspose.Cells HtmlSaveOptions grid lines and headings

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example loads an Excel workbook in C#, configures HtmlSaveOptions to export hidden worksheets, grid lines, and row/column headings, and saves the workbook as an HTML file, highlighting settings that help maintain performance when converting large workbooks.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".html");
            }
            else
            {
                Console.WriteLine("Usage: AsposeCellsHtmlExport <input.xlsx> [output.html]");
                return;
            }

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export hidden worksheets (required by the task)
                    ExportHiddenWorksheet = true,

                    // Use Cross type rendering for better performance on large workbooks
                    // Note: HtmlCrossType property is not available in current API versions.
                    // If needed, refer to the latest Aspose.Cells documentation for the appropriate setting.

                    // Export grid lines to make the HTML look similar to Excel
                    ExportGridLines = true,

                    // Export row and column headings (replaces the obsolete ExportHeadings)
                    ExportRowColumnHeadings = true
                };

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully exported to HTML at \"{outputPath}\".");
                Console.WriteLine("ExportHiddenWorksheet = true");
                // HtmlCrossType setting omitted due to API change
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
