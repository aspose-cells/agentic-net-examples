// Title: Load an HTML file into Aspose.Cells, modify a cell, and save as HTML without external CSS (C#)
// Common Searches: C# Aspose.Cells load html workbook and edit cell value | How to prevent CSS file generation when saving workbook to HTML using Aspose.Cells | Export only the active worksheet to HTML with Aspose.Cells C# example | Aspose.Cells HtmlSaveOptions disable external CSS and export single sheet | Modify cell B2 in HTML-loaded workbook using Aspose.Cells C#
// Tags: LoadOptions LoadFormat.Html | Workbook.Load from HTML file | Cell.PutValue edit cell C# | HtmlSaveOptions ExportWorksheetCSSSeparately false | HtmlSaveOptions ExportActiveWorksheetOnly true

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlDemo
{
    // The example loads an HTML file into an Aspose.Cells Workbook using LoadOptions with LoadFormat.Html, updates cell B2, and saves the workbook back to HTML with HtmlSaveOptions configured to suppress external CSS generation and to export only the active worksheet.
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
                Console.WriteLine($"Error: Input file \"{inputHtmlPath}\" not found.");
                return;
            }

            try
            {
                // Load the HTML file into a Workbook.
                // LoadOptions with LoadFormat.Html ensures the file is interpreted as HTML.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Access the first worksheet (the HTML is loaded into the first sheet by default)
                Worksheet worksheet = workbook.Worksheets[0];

                // Modify a cell – for example, write a new value into B2
                Cell targetCell = worksheet.Cells["B2"];
                targetCell.PutValue("Modified by Aspose.Cells");

                // Prepare HTML save options.
                // ExportWorksheetCSSSeparately = false ensures no external CSS file is created.
                // ExportActiveWorksheetOnly = true exports only the active worksheet.
                HtmlSaveOptions htmlSaveOptions = new HtmlSaveOptions
                {
                    ExportWorksheetCSSSeparately = false,
                    ExportActiveWorksheetOnly = true
                };

                // Save the modified workbook back to HTML.
                workbook.Save(outputHtmlPath, htmlSaveOptions);

                Console.WriteLine($"Successfully saved modified HTML to \"{outputHtmlPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
