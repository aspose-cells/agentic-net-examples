using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace RenderRangeToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - Input Excel file path (optional, default: input.xlsx)
            // 1 - Output PDF file path (optional, default: output.pdf)
            // 2 - Range to render (optional, default: A1:D20)
            // 3 - Page orientation: Portrait or Landscape (optional, default: Portrait)
            // 4 - Margin in inches (optional, default: 0.5)

            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.pdf";
            string range = args.Length > 2 ? args[2] : "A1:D20";
            string orientationArg = args.Length > 3 ? args[3] : "Portrait";
            string marginInchesArg = args.Length > 4 ? args[4] : "0.5";

            // Verify input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Parse orientation using PageOrientationType (available in all recent versions)
            PageOrientationType orientationType = PageOrientationType.Portrait;
            if (orientationArg.Equals("Landscape", StringComparison.OrdinalIgnoreCase))
                orientationType = PageOrientationType.Landscape;

            // Parse margin (in inches) and convert to points (1 inch = 72 points)
            if (!double.TryParse(marginInchesArg, out double marginInches))
            {
                Console.WriteLine($"Invalid margin value '{marginInchesArg}'. Using default 0.5 inches.");
                marginInches = 0.5;
            }
            double marginPoints = marginInches * 72.0;

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Apply page orientation to the whole workbook
                workbook.Settings.SetPageOrientationType(orientationType);

                // Use the first worksheet (you can modify to select another sheet)
                Worksheet worksheet = workbook.Worksheets[0];

                // Set the print area to the desired range
                worksheet.PageSetup.PrintArea = range;

                // Apply custom margins (same value for all sides for simplicity)
                worksheet.PageSetup.LeftMargin = marginPoints;
                worksheet.PageSetup.RightMargin = marginPoints;
                worksheet.PageSetup.TopMargin = marginPoints;
                worksheet.PageSetup.BottomMargin = marginPoints;

                // Create PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure that only the defined print area is saved
                    OnePagePerSheet = false,
                    // Example compliance setting
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("PDF generation completed successfully.");
                Console.WriteLine($"Input file   : {inputPath}");
                Console.WriteLine($"Output file  : {outputPath}");
                Console.WriteLine($"Rendered range: {range}");
                Console.WriteLine($"Orientation  : {orientationType}");
                Console.WriteLine($"Margins (inches): {marginInches}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during PDF rendering:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}