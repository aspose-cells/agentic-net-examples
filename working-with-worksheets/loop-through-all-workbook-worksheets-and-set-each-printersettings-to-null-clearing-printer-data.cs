using System;
using System.IO;
using Aspose.Cells;

namespace ClearPrinterSettingsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: ClearPrinterSettingsDemo <input.xlsx> [output.xlsx]");
                Console.WriteLine("If output file is omitted, the input file will be overwritten.");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length == 2 ? args[1] : inputPath;

            // Verify the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Loop through each worksheet and clear its printer settings
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The PrinterSettings property belongs to the PageSetup object.
                    // Setting it to null removes any stored printer configuration.
                    sheet.PageSetup.PrinterSettings = null;
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully cleared printer settings for all worksheets.");
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}