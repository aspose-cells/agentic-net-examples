// Title: Convert an Excel workbook to PDF without embedding fonts using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# save workbook as PDF without embedding standard fonts | reduce PDF size when converting Excel to PDF with Aspose.Cells .NET | PdfSaveOptions EmbedStandardWindowsFonts false example in C# | how to disable font embedding in Aspose.Cells PDF export | C# code to convert .xlsx to .pdf with minimal file size using Aspose.Cells
// Tags: Aspose.Cells PdfSaveOptions EmbedStandardWindowsFonts | Excel to PDF conversion without font embedding .NET | reduce PDF output size Aspose.Cells | C# workbook to PDF with disabled font embedding | Aspose.Cells PDF export font settings

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExample
{
    // The example loads an Excel workbook, sets PdfSaveOptions.EmbedStandardWindowsFonts to false to prevent embedding standard Windows fonts, and saves the workbook as a PDF, resulting in a smaller output file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input workbook path
            string inputPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default input file name
                inputPath = "input.xlsx";
            }

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            // Determine output PDF path
            string outputPath = Path.ChangeExtension(inputPath, ".pdf");

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Disable embedding of standard Windows fonts to reduce file size.
                    // Fonts for characters > 127 are always embedded; this flag affects ASCII range.
                    EmbedStandardWindowsFonts = false,

                    // Optional: you can also control image quality or other settings here.
                    // For example, reduce image quality to further shrink size:
                    // ImageQuality = 70
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to PDF \"{outputPath}\" with font embedding disabled.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
