// Title: Convert an Excel workbook to HTML using Aspose.Cells default HtmlSaveOptions in C#
// Common Searches: C# code to save an .xlsx workbook as HTML with Aspose.Cells default settings | How to export Excel to HTML using Aspose.Cells HtmlSaveOptions in .NET | Aspose.Cells example for converting Excel file to HTML without custom options | Programmatically convert Excel workbook to HTML using Aspose.Cells in C# | Default HTML conversion of Excel workbook using Aspose.Cells library
// Tags: Aspose.Cells default HTML export | C# convert Excel workbook to HTML | Workbook.Save HTML Aspose.Cells | Excel to HTML conversion using Aspose.Cells | Load workbook and export as HTML in .NET

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel file into an Aspose.Cells Workbook, creates a default HtmlSaveOptions object, and saves the workbook as an HTML file, handling missing files and runtime errors.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If not provided via command‑line arguments, use defaults.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : Path.ChangeExtension(inputPath, ".html");

        try
        {
            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
                return;
            }

            // Load the workbook from the specified Excel file.
            Workbook workbook = new Workbook(inputPath);

            // Create default HTML save options.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

            // Save the workbook as an HTML file using the default options.
            workbook.Save(outputPath, htmlOptions);

            Console.WriteLine($"Successfully converted \"{inputPath}\" to HTML at \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors.
            Console.Error.WriteLine("An unexpected error occurred during conversion:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
