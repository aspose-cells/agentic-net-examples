// Title: Convert Excel (.xlsx) to HTML with Aspose.Cells in C# while preserving calculated values
// Common Searches: C# Aspose.Cells export workbook to HTML with formula results | How to calculate formulas before saving Excel as HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions embed images and show values not formulas | Command line tool to convert .xlsx to .html with Aspose.Cells .NET | Export entire workbook to HTML with calculated values in C#
// Tags: Aspose.Cells workbook.CalculateFormula | Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 | Aspose.Cells export workbook to HTML | C# convert .xlsx to .html with calculated values | Aspose.Cells prevent formula strings in HTML output

using System;
using System.IO;
using Aspose.Cells;

namespace ExportExcelToHtml
{
    // The example loads an .xlsx file, forces all formulas to be evaluated using Workbook.CalculateFormula, configures HtmlSaveOptions to export the full workbook and embed images as Base64, then saves the result as an .html file. It supports command‑line arguments for input and output paths and includes basic error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are provided, use them; otherwise use default names in the executable directory.
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".html");
            }
            else
            {
                // Default file names (must exist in the same folder as the executable).
                inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
                outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.html");
            }

            Console.WriteLine($"Input Excel file: {inputPath}");
            Console.WriteLine($"Output HTML file: {outputPath}");

            // Validate input file existence.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Ensure all formulas are calculated so that their values are available.
                workbook.CalculateFormula();

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    // Export the whole workbook (not only the active worksheet).
                    ExportActiveWorksheetOnly = false,
                    // Embed images directly into the HTML as Base64 strings.
                    ExportImagesAsBase64 = true
                };

                // Save the workbook as HTML.
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                // Output full exception details to aid debugging.
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
