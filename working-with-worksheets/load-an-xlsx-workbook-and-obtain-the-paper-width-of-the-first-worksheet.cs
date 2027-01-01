using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPaperWidthDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            // If a command‑line argument is supplied, use it; otherwise fall back to "sample.xlsx" in the executable directory.
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.xlsx");

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook from the specified XLSX file.
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (index 0).
                Worksheet firstWorksheet = workbook.Worksheets[0];

                // Obtain the paper width from the worksheet's PageSetup.
                // PaperWidth is expressed in points (1 point = 1/72 inch).
                double paperWidth = firstWorksheet.PageSetup.PaperWidth;

                // Output the result.
                Console.WriteLine($"Paper width of the first worksheet (\"{firstWorksheet.Name}\"): {paperWidth} points");
                Console.WriteLine($"(Approximately {paperWidth / 72.0:F2} inches)");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., corrupted file, unsupported format) is reported.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Environment.Exit(1);
            }
        }
    }
}