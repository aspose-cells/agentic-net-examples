using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfConversion
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // You can modify these paths as needed or pass them via command‑line arguments.
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            // If command‑line arguments are provided, use them.
            if (args.Length >= 1)
                inputPath = args[0];
            if (args.Length >= 2)
                outputPath = args[1];

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook from the XLSX file.
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook has at least two worksheets.
                if (workbook.Worksheets.Count < 2)
                {
                    Console.Error.WriteLine("Error: The workbook does not contain a second worksheet.");
                    return;
                }

                // Access the second worksheet (index 1).
                Worksheet secondSheet = workbook.Worksheets[1];

                // Set the paper size of the second sheet to A3.
                // PaperSizeType.PaperA3 is the exact enum value for A3 size.
                secondSheet.PageSetup.PaperSize = PaperSizeType.PaperA3;

                // Save the workbook as a PDF file.
                workbook.Save(outputPath, SaveFormat.Pdf);

                Console.WriteLine($"Successfully converted \"{inputPath}\" to PDF with A3 paper size on the second sheet.");
                Console.WriteLine($"PDF saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}