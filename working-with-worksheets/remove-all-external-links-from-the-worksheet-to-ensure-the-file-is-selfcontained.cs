using System;
using Aspose.Cells;

namespace RemoveExternalLinksDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default input file name (ensure this file exists in the working directory)
                inputPath = "input.xlsx";
            }

            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputPath = args[1];
            }
            else
            {
                // Default output file name
                outputPath = "output_no_external_links.xlsx";
            }

            try
            {
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);

                // Remove all external links from the workbook
                Console.WriteLine("Removing external links...");
                workbook.RemoveExternalLinks();

                // Save the modified workbook
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Operation completed successfully. The workbook is now self‑contained.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}