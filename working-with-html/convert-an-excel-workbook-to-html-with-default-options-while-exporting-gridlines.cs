// Title: Export an Excel workbook to HTML with gridlines using Aspose.Cells for .NET (C#)
// Common Searches: how to export Excel to HTML with gridlines using Aspose.Cells C# | Aspose.Cells HtmlSaveOptions ExportGridLines example | C# convert .xlsx file to HTML preserving gridlines | save workbook as HTML with default options Aspose.Cells .NET | export Excel gridlines to HTML using Aspose.Cells library
// Tags: Aspose.Cells HtmlSaveOptions ExportGridLines | C# Excel to HTML conversion Aspose | export gridlines to HTML Aspose.Cells | default HTML save options Aspose.Cells | Workbook.Save HTML with gridlines .NET

using System;
using Aspose.Cells;

namespace ExcelToHtmlExport
{
    // Loads an Excel workbook, configures HtmlSaveOptions to export gridlines, and saves the file as HTML using Aspose.Cells with default settings.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are not provided, use default sample files in the executable directory.
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names
                inputPath = "Sample.xlsx";
                outputPath = "Sample.html";

                Console.WriteLine("Usage: ExcelToHtmlExport <input.xlsx> <output.html>");
                Console.WriteLine($"No arguments supplied. Falling back to default files:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            try
            {
                // Verify that the input file exists.
                if (!System.IO.File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Create HTML save options with default settings.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

                // Ensure gridlines are exported.
                htmlOptions.ExportGridLines = true;

                // Save the workbook as HTML.
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook successfully converted to HTML with gridlines.");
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
