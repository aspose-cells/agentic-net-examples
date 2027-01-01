using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        // Adjust these paths as needed for your environment.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at \"{inputPath}\".");
            return;
        }

        try
        {
            // Load the existing workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Ensure the workbook has at least two worksheets.
            if (workbook.Worksheets.Count < 2)
            {
                Console.WriteLine("Error: The workbook does not contain a second worksheet to hide.");
                return;
            }

            // Hide the second worksheet (index 1, zero‑based).
            Worksheet secondWorksheet = workbook.Worksheets[1];
            secondWorksheet.IsVisible = false;

            // Save the modified workbook to the output path in XLSX format.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Success: Workbook saved with the second worksheet hidden at \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any unexpected errors.
            Console.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}