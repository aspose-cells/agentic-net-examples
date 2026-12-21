// Title: Convert an Excel workbook to PDF with Aspose.Cells for .NET (comments are not rendered as footnotes)
// Common Searches: asp.net convert excel file to pdf using aspose.cells c# | how to include cell comments when saving workbook as pdf with aspose.cells | asp.net aspose.cells pdfsaveoptions comment footnote support | c# handle missing excel file before converting to pdf with aspose.cells | asp.net save workbook to pdf and capture conversion errors using aspose.cells | c# aspose.cells export workbook to pdf without comment footnotes
// Tags: Aspose.Cells PDF conversion C# | PdfSaveOptions configuration Aspose.Cells | Excel to PDF export using Aspose.Cells | cell comment handling in Aspose.Cells PDF export | workbook save as PDF error handling C#

using System;
using System.IO;
using Aspose.Cells;

// The example loads an Excel workbook, verifies the input file exists, creates a PdfSaveOptions object (noting that comment‑as‑footnote rendering is not supported), saves the workbook as a PDF, and writes success or error messages to the console.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath = "output.pdf";

        if (args.Length > 0)
        {
            inputPath = args[0];
        }
        else
        {
            // Default input file name; ensure this file exists in the working directory
            inputPath = "input.xlsx";
        }

        // Verify that the input workbook exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at \"{inputPath}\".");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Configure PDF save options (comments as footnotes not supported in this version)
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Save the workbook as a PDF using the configured options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: Workbook \"{inputPath}\" has been converted to PDF.");
            Console.WriteLine($"Output file: {outputPath}");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.WriteLine("An error occurred while converting the workbook to PDF:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
