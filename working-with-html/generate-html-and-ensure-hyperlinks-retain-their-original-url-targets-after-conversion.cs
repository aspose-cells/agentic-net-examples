// Title: Convert an Excel workbook to HTML with Aspose.Cells in C# while preserving hyperlink URLs
// Common Searches: how to keep hyperlink URLs when converting Excel to HTML using Aspose.Cells in C# | Aspose.Cells C# export workbook to HTML preserving links | C# save Excel file as HTML with original hyperlink targets Aspose | convert multiple worksheets to a single HTML file Aspose.Cells C# | set UTF-8 encoding for HTML export with Aspose.Cells C#
// Tags: Aspose.Cells HtmlSaveOptions hyperlink preservation | C# Excel to HTML conversion using Aspose.Cells | HTML export with UTF-8 encoding Aspose.Cells | export all worksheets to HTML Aspose.Cells | retain original hyperlink URLs Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Saving;

// This C# console program validates input arguments, loads an Excel workbook with Aspose.Cells, configures HtmlSaveOptions to export all worksheets using UTF-8 encoding, and saves the workbook as an HTML file. The generated HTML retains the original hyperlink URLs from the source workbook.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_file> <output_html_file>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Ensure the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified Excel file
            Workbook workbook = new Workbook(inputPath);

            // Configure HTML save options
            HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Export all worksheets (set to true to export only the active sheet)
                ExportActiveWorksheetOnly = false,

                // Use UTF-8 encoding for the generated HTML
                Encoding = Encoding.UTF8
            };

            // Save the workbook as HTML
            workbook.Save(outputPath, saveOptions);

            Console.WriteLine($"Successfully converted '{inputPath}' to HTML.");
            Console.WriteLine($"Output file: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}
