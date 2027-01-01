// Title: Export only visible worksheets to HTML using Aspose.Cells for .NET by disabling ExportHiddenWorksheet
// Common Searches: Aspose.Cells C# export visible worksheets to HTML without hidden sheets | How to prevent hidden worksheets from being saved in HTML with Aspose.Cells | Set ExportHiddenWorksheet false in HtmlSaveOptions example C# | Save Excel workbook as HTML excluding hidden sheets using Aspose.Cells .NET | Aspose.Cells HtmlSaveOptions ExportHiddenWorksheet property usage
// Tags: ExportHiddenWorksheet Aspose.Cells HtmlSaveOptions | HTML export visible worksheets .NET | exclude hidden sheets Excel to HTML | Aspose.Cells workbook to HTML settings | C# hide worksheet before HTML conversion

using System;
using System.IO;
using Aspose.Cells;

namespace ExportVisibleWorksheetsDemo
{
    // The sample loads an Excel workbook, optionally hides a worksheet, configures HtmlSaveOptions with ExportHiddenWorksheet set to false, and saves the workbook as HTML, ensuring that only visible worksheets are included in the output.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.html");

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!Directory.Exists(outputDir))
            {
                try
                {
                    Directory.CreateDirectory(outputDir);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output directory: {ex.Message}");
                    return;
                }
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // OPTIONAL: Hide the second worksheet (if it exists) to test the option.
                if (workbook.Worksheets.Count > 1)
                {
                    Worksheet hiddenSheet = workbook.Worksheets[1];
                    hiddenSheet.IsVisible = false;
                    Console.WriteLine($"Worksheet '{hiddenSheet.Name}' has been set to hidden.");
                }

                // Configure HTML save options to export only visible worksheets
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportHiddenWorksheet = false
                };

                // Save the workbook to HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to HTML at '{outputPath}'.");
                Console.WriteLine("Only visible worksheets were exported as per ExportHiddenWorksheet = false.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
