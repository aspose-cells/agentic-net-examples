using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlDivExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputHtmlPath = "input.html";
            string outputHtmlPath = "output.html";

            // Verify that the input HTML file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input HTML file not found at '{inputHtmlPath}'.");
                return;
            }

            try
            {
                // Load the HTML file into a workbook.
                // HtmlLoadOptions are not required for the current Aspose.Cells version.
                Workbook workbook = new Workbook(inputHtmlPath);
                Console.WriteLine("HTML loaded successfully.");

                // Modify a specific cell (e.g., B2) in the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["B2"].PutValue("Modified by Aspose.Cells");
                Console.WriteLine("Cell B2 modified.");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook back to HTML.
                // HtmlSaveOptions are not available in this version; saving with default options.
                workbook.Save(outputHtmlPath, SaveFormat.Html);
                Console.WriteLine($"Workbook saved to HTML at '{outputHtmlPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}