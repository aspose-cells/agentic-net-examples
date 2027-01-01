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

        // Prevent FileNotFoundException for the input file.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook from the input file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the original range (A1:C3).
            Aspose.Cells.Range originalRange = worksheet.Cells.CreateRange("A1:C3");

            // Offset the range by 3 rows (down) and 5 columns (right) using GetOffset.
            Aspose.Cells.Range offsetRange = originalRange.GetOffset(3, 5);

            // Clear all comments within the offset range.
            offsetRange.ClearComments();

            // Save the modified workbook to the output file.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Successfully cleared comments in the range {offsetRange.RefersTo}.");
            Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}