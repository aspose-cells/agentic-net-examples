// Title: Export only a defined print area from an Excel workbook to HTML using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export defined print area to HTML file | How to save only a specific range as HTML with Aspose.Cells .NET | Set print area and generate HTML with grid lines using Aspose.Cells | Export Excel print area to single HTML page with embedded images in C# | Aspose.Cells HtmlSaveOptions ExportPrintAreaOnly example
// Tags: Aspose.Cells HTML export of print area | HtmlSaveOptions ExportPrintAreaOnly setting | Base64 image embedding Aspose.Cells HTML output | Grid lines inclusion Aspose.Cells HTML export | Worksheet print area definition Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace ExportPrintAreaToHtml
{
    // The sample loads an Excel workbook, defines a print area on the first worksheet, configures HtmlSaveOptions to export only that area with grid lines and Base64‑encoded images, and saves the result as a single HTML file.
    class Program
    {
        static int Main(string[] args)
        {
            // Determine input and output file paths.
            // If not provided via command line, default to "input.xlsx" and "output.html" in the executable directory.
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.html");

            // Validate the input workbook exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at \"{inputPath}\".");
                return 1;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Choose the worksheet you want to export.
                // Here we use the first worksheet (index 0).
                Worksheet sheet = workbook.Worksheets[0];

                // Define the print area that should be exported.
                // Adjust the range as needed for your data.
                sheet.PageSetup.PrintArea = "A1:C10";

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export only the defined print area.
                    ExportPrintAreaOnly = true,

                    // Optional: include grid lines for better visual fidelity.
                    ExportGridLines = true,

                    // Optional: export column/row headings (set to false to keep output minimal).
                    ExportHeadings = false,

                    // Optional: embed images as Base64 to keep a single HTML file.
                    ExportImagesAsBase64 = true
                };

                // Save the workbook as HTML using the configured options.
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Successfully exported print area to HTML:");
                Console.WriteLine($"  Input Workbook : {inputPath}");
                Console.WriteLine($"  Output HTML    : {outputPath}");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred while exporting to HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 2;
            }
        }
    }
}
