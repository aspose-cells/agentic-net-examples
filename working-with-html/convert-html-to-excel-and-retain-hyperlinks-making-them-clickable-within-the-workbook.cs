// Title: Convert HTML to an Excel workbook with clickable hyperlinks using Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells import HTML file and keep hyperlinks clickable | how to preserve hyperlink addresses when converting HTML to XLSX with Aspose.Cells | load HTML into a Workbook with HtmlLoadOptions and retain links in .NET | Aspose.Cells example to enumerate HyperlinkCollection after HTML import | convert sample.html to output.xlsx preserving links using Aspose.Cells
// Tags: HTML to XLSX conversion with Aspose.Cells | preserve hyperlinks during HTML import | HtmlLoadOptions hyperlink support | HyperlinkCollection enumeration in worksheets | save workbook as SaveFormat.Xlsx

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelWithHyperlinks
{
    // The sample program loads an HTML file into an Aspose.Cells Workbook using HtmlLoadOptions (which imports hyperlinks by default), optionally iterates each worksheet's HyperlinkCollection to display link addresses, ensures the output directory exists, and saves the result as an XLSX file, keeping all hyperlinks active and clickable.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source HTML file (optional, defaults to "sample.html").
        /// args[1] - Path to the destination Excel file (optional, defaults to "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Resolve input and output file paths
            string htmlPath = args.Length > 0 ? args[0] : "sample.html";
            string excelPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Validate the HTML source file
            if (!File.Exists(htmlPath))
            {
                Console.Error.WriteLine($"Error: HTML file not found at \"{Path.GetFullPath(htmlPath)}\"");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the HTML file into a Workbook.
                // -----------------------------------------------------------------
                // HtmlLoadOptions ensures that the HTML is parsed correctly.
                // Hyperlinks are imported by default.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();

                Workbook workbook = new Workbook(htmlPath, loadOptions);

                // -----------------------------------------------------------------
                // 2. (Optional) Verify that hyperlinks have been imported.
                // -----------------------------------------------------------------
                Console.WriteLine("Verifying imported hyperlinks...");
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    HyperlinkCollection links = sheet.Hyperlinks;
                    if (links.Count == 0) continue;

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {links.Count} hyperlink(s):");
                    foreach (Hyperlink link in links)
                    {
                        // Display the address of each hyperlink.
                        string address = link.Address ?? "(empty)";
                        Console.WriteLine($"  Address: {address}");
                    }
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook as an Excel file.
                // -----------------------------------------------------------------
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(excelPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(excelPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully converted \"{htmlPath}\" to \"{excelPath}\".");
                Console.WriteLine("All hyperlinks are retained and clickable in the resulting workbook.");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display a meaningful message.
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
