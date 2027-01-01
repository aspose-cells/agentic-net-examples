// Title: Export an Excel workbook to HTML with default settings while preserving conditional formatting using Aspose.Cells for .NET (C#)
// Common Searches: C# convert .xlsx to .html with Aspose.Cells and keep conditional formatting | Aspose.Cells HTMLSaveOptions default export example preserving styles | How to save an entire Excel workbook as HTML in .NET without losing formatting | Disable base64 image embedding when exporting Excel to HTML with Aspose.Cells | Export Excel workbook to HTML using default options in C# Aspose.Cells
// Tags: Aspose.Cells HTMLSaveOptions configuration | C# Excel to HTML conversion preserving formatting | default HTML export options Aspose.Cells | disable base64 image embedding Aspose.Cells | export entire workbook to HTML Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlExport
{
    // The sample loads an Excel file, sets HtmlSaveOptions with default values (including ExportActiveWorksheetOnly = false, ExportImagesAsBase64 = false, ExportWorksheetCSSSeparately = false), and saves the workbook as an HTML document while retaining conditional formatting and other cell styles.
    class Program
    {
        static void Main(string[] args)
        {
            // Resolve input and output paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.html";

            try
            {
                // Validate the source workbook
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Configure HTML save options (using only supported properties)
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = false,
                    ExportImagesAsBase64 = false,
                    ExportWorksheetCSSSeparately = false
                };

                // Perform the conversion
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine($"Workbook has been converted to HTML and saved as \"{outputPath}\".");

                // Verify that the HTML file was created
                if (File.Exists(outputPath))
                {
                    Console.WriteLine("Conversion completed successfully.");
                }
                else
                {
                    Console.Error.WriteLine("Error: HTML file was not created.");
                }
            }
            catch (Exception ex)
            {
                // Output detailed error information
                Console.Error.WriteLine("An exception occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
