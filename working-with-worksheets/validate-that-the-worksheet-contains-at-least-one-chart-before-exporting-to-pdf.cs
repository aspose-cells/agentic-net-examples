using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input Excel file and output PDF file
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.pdf>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Check if any worksheet contains at least one chart
            bool containsChart = false;
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.Charts.Count > 0)
                {
                    containsChart = true;
                    break;
                }
            }

            if (!containsChart)
            {
                Console.WriteLine("Validation failed: No charts were found in any worksheet. PDF export aborted.");
                return;
            }

            // Create PDF save options (optional customizations)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,               // Export each sheet on a separate PDF page
                Compliance = PdfCompliance.PdfA1b      // Example: set PDF/A compliance
            };

            // Save the workbook as PDF using the options
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"Success: PDF file saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}