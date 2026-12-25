using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetPaperDimensions
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                // Default file name if none provided.
                workbookPath = "input.xlsx";
            }

            // Verify that the file exists.
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Iterate through each worksheet and output its paper dimensions.
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    PageSetup setup = sheet.PageSetup;

                    // PaperSize is an enum (e.g., PaperA4, PaperLetter, etc.).
                    // PaperWidth and PaperHeight are expressed in points (1 point = 1/72 inch).
                    Console.WriteLine($"Worksheet {i + 1}/{workbook.Worksheets.Count}: \"{sheet.Name}\"");
                    Console.WriteLine($"  Paper Size   : {setup.PaperSize}");
                    Console.WriteLine($"  Paper Width  : {setup.PaperWidth} points ({setup.PaperWidth / 72.0:F2} inches)");
                    Console.WriteLine($"  Paper Height : {setup.PaperHeight} points ({setup.PaperHeight / 72.0:F2} inches)");
                    Console.WriteLine();
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}