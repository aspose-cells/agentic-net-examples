// Title: Convert an Excel workbook to minimal HTML (no CSS) with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export Excel to HTML without generating CSS | How to save an .xlsx file as plain HTML using Aspose.Cells .NET | C# code to convert a workbook to HTML with minimal styling via Aspose.Cells | Disable CSS output when converting Excel to HTML with Aspose.Cells in .NET
// Tags: Aspose.Cells HtmlSaveOptions default export | C# Excel to HTML conversion minimal CSS | Aspose.Cells disable stylesheet generation | save workbook as HTML Aspose.Cells .NET | minimal HTML output from Excel Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example loads an Excel workbook, creates HtmlSaveOptions with default settings (the ExportCss property is no longer available), ensures the output directory exists, and saves the workbook as an HTML file with minimal CSS. It includes error handling and logs the conversion result.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook from the input Excel file
                Workbook workbook = new Workbook(inputPath);

                // Create HTML save options with default settings
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);

                // Note: In recent Aspose.Cells versions the ExportCss property has been removed.
                // The default behavior already generates minimal HTML. If further CSS reduction is needed,
                // additional options such as ExportWorksheetCSSSeparately can be adjusted here.

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Successfully converted \"{inputPath}\" to HTML.");
                Console.WriteLine($"HTML file saved at: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                // Output any exception details to aid debugging
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
