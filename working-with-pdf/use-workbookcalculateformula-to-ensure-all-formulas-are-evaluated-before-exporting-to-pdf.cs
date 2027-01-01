using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file path (adjust as needed)
            string inputPath = "input.xlsx";
            // Output PDF file path
            string outputPath = "output.pdf";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure all formulas are evaluated
                workbook.CalculateFormula();

                // Optional: display a sample formula result
                try
                {
                    Worksheet firstSheet = workbook.Worksheets[0];
                    Cell sampleCell = firstSheet.Cells["B2"];
                    if (!string.IsNullOrEmpty(sampleCell.Formula))
                    {
                        Console.WriteLine($"Formula in B2: {sampleCell.Formula}");
                        Console.WriteLine($"Calculated value: {sampleCell.Value}");
                    }
                }
                catch
                {
                    // Ignore if the sample cell does not exist; not critical for PDF export
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    // Correct property name for embedding standard fonts
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}