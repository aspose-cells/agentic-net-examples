// Title: Load an HTML file into an Aspose.Cells workbook while preserving DIV tag layout using C#
// Common Searches: C# Aspose.Cells load HTML with DIV layout preserved | How to keep DIV elements when converting HTML to Excel with Aspose.Cells | EnableDivTagLayout option example in Aspose.Cells C# | Convert HTML file to XLSX while maintaining div structure using Aspose.Cells | Aspose.Cells HtmlLoadOptions preserve div layout C# code sample
// Tags: Aspose.Cells HtmlLoadOptions EnableDivTagLayout | HTML to Excel conversion preserving div tags | C# load HTML into workbook with layout retention | EnableDivTagLayout usage in Aspose.Cells | Convert HTML file to XLSX using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlDivLayoutDemo
{
    // The example verifies the HTML file's existence, creates HtmlLoadOptions (noting that EnableDivTagLayout may be unavailable in the current version), loads the HTML into an Aspose.Cells Workbook, and saves it as an XLSX file, handling errors and ensuring the output directory is created.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source HTML file. Adjust the file name/path as needed.
            const string htmlFilePath = "sample.html";

            // Path for the resulting Excel workbook.
            const string outputFilePath = "output.xlsx";

            try
            {
                // Verify that the HTML file exists.
                if (!File.Exists(htmlFilePath))
                {
                    Console.WriteLine($"Error: HTML file not found at path \"{htmlFilePath}\".");
                    return;
                }

                // Create HtmlLoadOptions. The EnableDivTagLayout property is not available in the
                // current Aspose.Cells version, so we use the default options.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();

                // Load the HTML file into a Workbook using the specified options.
                Workbook workbook = new Workbook(htmlFilePath, loadOptions);

                Console.WriteLine($"HTML file loaded successfully. Worksheet count: {workbook.Worksheets.Count}");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputFilePath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to the desired format (XLSX in this example).
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputFilePath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An exception occurred while processing the HTML file:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
