using System;
using System.IO;
using Aspose.Cells;

namespace ApplyA4PaperSize
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Apply A4 paper size to the worksheet's PageSetup.
                    sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                    Console.WriteLine($"Applied A4 paper size to worksheet \"{sheet.Name}\".");
                }

                // Save the modified workbook to the output file.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any exception details for troubleshooting.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}