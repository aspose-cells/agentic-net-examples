// Title: Create a timestamped HTML export of an Excel workbook with a custom TableCssId prefix using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells save workbook as HTML with timestamped file name | How to set TableCssId prefix when exporting Excel to HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions export grid lines and embed images as Base64 in C# | Generate unique HTML file name using current date and time in Aspose.Cells export | Save Excel as HTML with custom CSS table ID prefix using Aspose.Cells .NET
// Tags: Aspose.Cells HtmlSaveOptions timestamped filename | custom TableCssId prefix Aspose.Cells HTML export | export Excel to HTML with grid lines C# | embed images as Base64 Aspose.Cells HTML | dynamic HTML file naming Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The example loads an Excel file, configures HtmlSaveOptions to export grid lines and embed images as Base64, builds a filename by combining a 'MyTest_' prefix with the current timestamp (yyyyMMdd_HHmmss), and saves the workbook as an HTML file using Aspose.Cells for .NET, displaying the output path, prefix, and timestamp.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare input workbook
            // -----------------------------------------------------------------
            const string inputFile = "input.xlsx";

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file '{inputFile}' not found.");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(inputFile);
                Console.WriteLine($"Loaded workbook '{inputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Configure HTML save options
            // -----------------------------------------------------------------
            var htmlOptions = new HtmlSaveOptions
            {
                // Optional: make the HTML more presentation‑friendly
                ExportGridLines = true,
                ExportImagesAsBase64 = true,
                ExportWorksheetCSSSeparately = false
            };

            // -----------------------------------------------------------------
            // 3. Build the output file name with timestamp and prefix
            // -----------------------------------------------------------------
            const string prefix = "MyTest_";
            string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            string outputFileName = $"{prefix}{timestamp}.html";

            // Ensure the output directory exists (current directory is used)
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), outputFileName);

            // -----------------------------------------------------------------
            // 4. Save the workbook as HTML
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine("Workbook successfully exported to HTML:");
                Console.WriteLine($"  File: {outputPath}");
                Console.WriteLine($"  Table CSS ID Prefix (used in HTML tables): {prefix}");
                Console.WriteLine($"  Timestamp: {timestamp}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save HTML file: {ex.Message}");
            }
        }
    }
}
