// Title: Convert an Excel workbook to HTML with a custom table CSS ID using Aspose.Cells for .NET (C#)
// Common Searches: how to assign a custom id to the HTML table when exporting Excel with Aspose.Cells C# | Aspose.Cells HtmlSaveOptions TableCssId example for .NET | C# command line utility to convert .xlsx files to .html with a specific table id | export only the active worksheet to HTML using Aspose.Cells and set table CSS id | set TableCssId property in Aspose.Cells HTML export code sample
// Tags: Aspose.Cells HTML export custom table id | Excel workbook to HTML conversion C# Aspose.Cells | batch Excel to HTML conversion Aspose.Cells | active worksheet HTML export Aspose.Cells | configure TableCssId in Aspose.Cells HTML options

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // This C# console program validates command‑line arguments, loads an Excel file into an Aspose.Cells Workbook, sets HtmlSaveOptions.TableCssId to a custom identifier, and saves the workbook as an HTML file (optionally only the active worksheet).
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Error: No input file specified.");
                    Console.WriteLine("Usage: AsposeCellsHtmlExport.exe <input_excel_path> [output_html_path]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output path
                string outputPath;
                if (args.Length >= 2)
                {
                    outputPath = args[1];
                }
                else
                {
                    string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                    outputPath = Path.Combine(directory, fileNameWithoutExt + ".html");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Configure HTML save options with a custom TableCssId
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();
                htmlOptions.TableCssId = "customTableId"; // Custom CSS ID for the generated <table> element
                // Optional: export only the first worksheet
                // htmlOptions.ExportActiveWorksheetOnly = true;

                // Save as HTML
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook exported to HTML successfully at \"{outputPath}\".");
                Console.WriteLine($"The generated HTML table will have id=\"{htmlOptions.TableCssId}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
