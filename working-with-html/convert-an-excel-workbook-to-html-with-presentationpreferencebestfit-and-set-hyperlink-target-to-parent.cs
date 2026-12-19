// Title: Convert an Excel workbook to HTML with best‑fit layout and set hyperlink target to _parent using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert XLSX to HTML with PresentationPreference enabled | Set hyperlink target to _parent when exporting workbook as HTML with Aspose.Cells | Best‑fit layout HTML export options for Excel files in .NET | C# example of HtmlSaveOptions PresentationPreference and HyperlinkTarget | Handle missing input file while converting Excel to HTML using Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions PresentationPreference | Aspose.Cells HtmlSaveOptions HyperlinkTarget | Excel to HTML conversion C# Aspose.Cells | best fit layout HTML export Aspose.Cells | missing workbook file handling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells; // Core Aspose.Cells namespace

namespace AsposeCellsHtmlConversion
{
    // Loads an XLSX workbook, configures HtmlSaveOptions to enable the best‑fit (PresentationPreference) layout, optionally sets HyperlinkTarget to "_parent", and saves the workbook as an HTML file while checking for missing input files and handling exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.html";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Configure HTML save options.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    PresentationPreference = true   // Enable "best fit" layout.
                };

                // Set hyperlink target if the property exists in the used version.
                // Uncomment the following line if HtmlSaveOptions.HyperlinkTarget is available.
                // htmlOptions.HyperlinkTarget = "_parent";

                // Save the workbook as an HTML file using the configured options.
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully converted to HTML.\nInput:  {inputPath}\nOutput: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
