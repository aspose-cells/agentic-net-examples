// Title: Convert an XLSX workbook to HTML using Aspose.Cells for .NET with default SaveFormat.Html
// Common Searches: C# Aspose.Cells convert Excel file to HTML preserving formatting | How to export an entire workbook to HTML with Aspose.Cells .NET | SaveFormat.Html default options Aspose.Cells example | Aspose.Cells load XLSX and generate HTML output in C# | Command line tool to convert input.xlsx to output.html using Aspose.Cells
// Tags: Aspose.Cells workbook.Save HTML export | C# XLSX to HTML conversion using Aspose.Cells | default SaveFormat.Html settings Aspose.Cells | preserve worksheet content Aspose.Cells HTML output | command line Excel to HTML Aspose.Cells example

using System;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // This C# program loads an XLSX workbook with Aspose.Cells and saves it as an HTML file using the default SaveFormat.Html settings, which retain all worksheet content and formatting.
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                Console.WriteLine("Usage: AsposeCellsHtmlExport <input.xlsx> <output.html>");
                Console.WriteLine("No arguments supplied, using default file names in the current directory.");
                inputPath = "input.xlsx";
                outputPath = "output.html";
            }

            if (!System.IO.File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified XLSX file
                Workbook workbook = new Workbook(inputPath);

                // Export the entire workbook to HTML using default settings (preserves all content)
                workbook.Save(outputPath, SaveFormat.Html);

                Console.WriteLine($"Successfully exported '{inputPath}' to HTML at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the conversion process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
