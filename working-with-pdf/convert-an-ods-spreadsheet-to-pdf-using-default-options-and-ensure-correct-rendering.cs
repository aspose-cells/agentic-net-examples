// Title: Convert an ODS (OpenDocument Spreadsheet) to PDF in C# using Aspose.Cells default settings
// Common Searches: C# code to convert an ODS file to PDF with Aspose.Cells | Aspose.Cells convert OpenDocument spreadsheet to PDF using default options | How to load an ODS workbook and save as PDF in .NET | Sample program for ODS to PDF conversion with Aspose.Cells in C#
// Tags: ODS to PDF conversion Aspose.Cells C# | Workbook.Save with SaveFormat.Pdf | default PDF rendering Aspose.Cells | OpenDocument spreadsheet loading Aspose.Cells | exception handling spreadsheet conversion C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an ODS workbook using Aspose.Cells, then saves it as a PDF with the default rendering options (SaveFormat.Pdf). It includes path handling, file existence checks, and basic exception handling to ensure reliable conversion.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If arguments are not supplied, fall back to default file names in the executable's directory.
        string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.ods");
        string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.pdf");

        // Verify that the ODS file exists before attempting conversion.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input ODS file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the ODS workbook. Aspose.Cells automatically detects the format.
            Workbook workbook = new Workbook(inputPath);

            // Save the workbook as PDF using default rendering options.
            // SaveFormat.Pdf selects the PDF renderer internally.
            workbook.Save(outputPath, SaveFormat.Pdf);

            // Confirm that the PDF file was created.
            if (File.Exists(outputPath))
            {
                Console.WriteLine($"Conversion successful. PDF saved to '{outputPath}'.");
            }
            else
            {
                Console.WriteLine("Conversion completed but the PDF file was not found.");
            }
        }
        catch (Exception ex)
        {
            // Output any exception details to aid troubleshooting.
            Console.WriteLine($"An error occurred during conversion: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
