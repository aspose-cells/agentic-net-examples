// Title: Convert HTML with CSS‑based conditional formatting to an XLSX workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to convert HTML to Excel while keeping CSS conditional formatting with Aspose.Cells in C# | Aspose.Cells C# example for loading HTML and preserving style rules in the resulting XLSX | using HtmlLoadOptions to retain CSS classes when converting HTML tables to an Excel workbook | command line tool to transform styled HTML pages into XLSX files with Aspose.Cells | preserve CSS‑based conditional formatting during HTML to Excel conversion in .NET
// Tags: Aspose.Cells HtmlLoadOptions CSS style preservation | HTML to XLSX conversion with conditional formatting | C# workbook creation from HTML using Aspose | preserve CSS class formatting in Excel output | command‑line HTML to Excel conversion .NET

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelWithConditionalFormatting
{
    // The sample program validates input arguments, ensures the output directory exists, loads an HTML file into an Aspose.Cells Workbook using default HtmlLoadOptions (which attempts to retain CSS‑based conditional formatting), and saves the workbook as an XLSX file, handling errors and reporting progress via console output.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Validate input arguments
            // -----------------------------------------------------------------
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToExcelWithConditionalFormatting <inputHtmlPath> <outputExcelPath>");
                return;
            }

            string inputHtmlPath = args[0];
            string outputExcelPath = args[1];

            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: The input HTML file \"{inputHtmlPath}\" does not exist.");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Ensure output directory exists
            // -----------------------------------------------------------------
            try
            {
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outputExcelPath));
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(ex.Message);
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 3. Load the HTML file into a Workbook
                // -----------------------------------------------------------------
                Console.WriteLine("Loading HTML file...");
                HtmlLoadOptions loadOptions = new HtmlLoadOptions(); // default options preserve formatting where possible
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // -----------------------------------------------------------------
                // 4. Save the workbook as an Excel file
                // -----------------------------------------------------------------
                Console.WriteLine($"Saving workbook to \"{outputExcelPath}\"...");
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
