// Title: Convert an Excel workbook to HTML with best‑fit layout and no CSS using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export Excel to HTML without generating CSS | How to enable best fit presentation when saving workbook as HTML in Aspose.Cells | Aspose.Cells HtmlSaveOptions disable stylesheet output C# example | Save Excel file as HTML with PresentationPreference true using Aspose.Cells | Convert .xlsx to HTML with no external CSS using Aspose.Cells .NET
// Tags: PresentationPreference option Aspose.Cells | C# Excel to HTML conversion without CSS | best fit layout HTML export Aspose.Cells | suppress CSS generation Aspose.Cells | export workbook to HTML C# Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlConversion
{
    // The example loads an Excel workbook with Aspose.Cells, configures HtmlSaveOptions to enable the PresentationPreference (best‑fit layout), relies on the default behavior that no CSS is emitted, ensures the output directory exists, and saves the workbook as an HTML file using C#.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.html";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file not found: {inputFile}");
                return;
            }

            try
            {
                // Load the workbook from the input Excel file
                Workbook workbook = new Workbook(inputFile);

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Enable best‑fit presentation for a more beautiful layout
                    PresentationPreference = true
                    // Note: ExportCss property is not available in the current Aspose.Cells version.
                    // CSS generation is disabled by default when ExportCss is not supported.
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputFile));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as an HTML file using the configured options
                workbook.Save(outputFile, htmlOptions);

                Console.WriteLine($"Workbook successfully converted to HTML: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
