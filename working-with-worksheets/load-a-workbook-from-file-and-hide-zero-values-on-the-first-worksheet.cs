using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the input file path.
        // If a path is supplied as a command‑line argument it is used,
        // otherwise the program looks for "input.xlsx" in the current directory.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet firstSheet = workbook.Worksheets[0];

            // Hide zero values on this worksheet.
            firstSheet.DisplayZeros = false;

            // Prepare an output file name.
            string outputPath = Path.Combine(
                Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                "output_hide_zeros.xlsx");

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Successfully loaded \"{inputPath}\".");
            Console.WriteLine("Zero values are now hidden on the first worksheet.");
            Console.WriteLine($"Modified workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}