// Title: Convert an Excel workbook to HTML with BestFit layout using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells export Excel to HTML with PresentationPreference BestFit | How to enable auto column width when saving a workbook as HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions PresentationPreference true example in .NET | Generate responsive HTML from .xlsx with best‑fit layout in C# | Save Excel file as HTML preserving layout using Aspose.Cells library
// Tags: Aspose.Cells HtmlSaveOptions PresentationPreference | Excel to HTML BestFit layout | C# Aspose.Cells HTML export auto column width | Save workbook as HTML Aspose.Cells | BestFit HTML rendering with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlWithBestFit
{
    // The sample loads an existing .xlsx file into an Aspose.Cells Workbook, configures HtmlSaveOptions with PresentationPreference set to true for BestFit column sizing, and saves the workbook as an HTML file, handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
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

                // Configure HTML save options with PresentationPreference (BestFit)
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                htmlOptions.PresentationPreference = true; // Enable BestFit layout

                // Save the workbook as an HTML file using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine("Workbook successfully converted to HTML with PresentationPreference.BestFit.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
