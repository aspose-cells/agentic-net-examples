using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Ensure the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Input file not found: {inputPath}");

            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the source range (A1:B5) whose formatting will be copied.
            Aspose.Cells.Range sourceRange = worksheet.Cells.CreateRange("A1:B5");

            // Define the destination range (C1:D5) that will receive the formatting.
            Aspose.Cells.Range destinationRange = worksheet.Cells.CreateRange("C1:D5");

            // Copy only the style (formatting) from the source range to the destination range.
            destinationRange.CopyStyle(sourceRange);

            // Save the modified workbook to the output file.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Formatting successfully copied from {sourceRange.Address} to {destinationRange.Address}.");
            Console.WriteLine($"Workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
        }
    }
}