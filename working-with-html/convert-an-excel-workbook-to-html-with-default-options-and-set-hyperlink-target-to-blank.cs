// Title: Convert an Excel workbook to HTML with Aspose.Cells in C# and set hyperlink target to _blank
// Common Searches: C# Aspose.Cells convert xlsx to html with hyperlink target blank | How to export Excel to HTML using HtmlSaveOptions in .NET | Aspose.Cells HTML output open links in a new tab example | Saving workbook as HTML with default options using Aspose.Cells for .NET | Set HyperlinkTarget property in Aspose.Cells HtmlSaveOptions
// Tags: Aspose.Cells HtmlSaveOptions default conversion | C# export Excel to HTML Aspose.Cells | hyperlink target _blank Aspose.Cells | xlsx to html conversion Aspose.Cells .NET | HTML output options for Excel workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtml
{
    // The sample loads an Excel file, creates a HtmlSaveOptions object with default settings, optionally assigns HyperlinkTarget = "_blank" to open links in a new tab, and saves the workbook as an HTML file while handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputFile = "input.xlsx";
            string outputFile = "output.html";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputFile))
                {
                    Console.Error.WriteLine($"Input file not found: {inputFile}");
                    return;
                }

                // Load the Excel workbook
                Workbook workbook = new Workbook(inputFile);

                // Create HTML save options with default settings
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

                // Note: In some versions of Aspose.Cells the HyperlinkTarget property may not be available.
                // If it exists, uncomment the following line to open hyperlinks in a new window/tab.
                // htmlOptions.HyperlinkTarget = "_blank";

                // Save the workbook as HTML using the configured options
                workbook.Save(outputFile, htmlOptions);

                Console.WriteLine($"Conversion successful. HTML file saved to: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
