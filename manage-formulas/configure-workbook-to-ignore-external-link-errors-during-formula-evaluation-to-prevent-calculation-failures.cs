using System;
using System.IO;
using Aspose.Cells;

namespace IgnoreExternalLinksDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook that may contain external links.
            // Replace with your actual file path.
            string inputPath = "InputWithExternalLinks.xlsx";
            // Path where the processed workbook will be saved.
            string outputPath = "Output_IgnoringExternalLinks.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: '{inputPath}'.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Configure calculation options to ignore errors (including external link errors).
                // ------------------------------------------------------------
                CalculationOptions calcOptions = new CalculationOptions
                {
                    IgnoreError = true
                };

                // Perform calculation with the specified options.
                workbook.CalculateFormula(calcOptions);

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook after calculation.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook processed successfully. Saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}