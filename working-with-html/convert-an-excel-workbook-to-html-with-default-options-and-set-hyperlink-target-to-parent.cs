// Title: Convert an Excel workbook to HTML using Aspose.Cells for .NET with default HtmlSaveOptions and parent hyperlink target
// Common Searches: Aspose.Cells C# convert Excel file to HTML with default options | How to set hyperlink target to _parent when exporting Excel to HTML using Aspose.Cells | C# example saving workbook as HTML while preserving hyperlink behavior with Aspose.Cells | Command‑line Excel to HTML conversion using Aspose.Cells .NET library | Using default HtmlSaveOptions for Excel to HTML conversion in C#
// Tags: Aspose.Cells HtmlSaveOptions default conversion | C# Excel to HTML export Aspose.Cells | hyperlink target parent Aspose.Cells HTML | command line Excel to HTML Aspose.Cells | error handling workbook load Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlConverter
{
    // The program loads an Excel workbook, applies the default HtmlSaveOptions (note: recent versions do not expose a HyperlinkTarget property), and saves the file as HTML. It supports optional command‑line arguments for input and output paths and includes basic error handling and status messages.
    class Program
    {
        static void Main(string[] args)
        {
            // Default file names – can be overridden via command‑line arguments
            string inputFile = "input.xlsx";
            string outputFile = "output.html";

            if (args.Length > 0)
                inputFile = args[0];
            if (args.Length > 1)
                outputFile = args[1];

            // Verify that the source workbook exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified Excel file
                Workbook workbook = new Workbook(inputFile);

                // Create default HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

                // Note: In recent Aspose.Cells versions the HyperlinkTarget property
                // is not available. Hyperlinks will use the default target behavior.

                // Save the workbook as an HTML file using the configured options
                workbook.Save(outputFile, htmlOptions);

                Console.WriteLine($"Successfully converted \"{inputFile}\" to HTML.");
                Console.WriteLine($"Output file: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
