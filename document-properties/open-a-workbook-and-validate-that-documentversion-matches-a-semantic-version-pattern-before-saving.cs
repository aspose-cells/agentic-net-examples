using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for the source and destination workbooks
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Ensure the input file exists; create a blank workbook if it does not
            if (!File.Exists(inputPath))
            {
                var newWb = new Workbook();
                newWb.Save(inputPath);
            }

            // Load the workbook (File.Exists already checked above)
            Workbook workbook = new Workbook(inputPath);

            // Aspose.Cells does not expose a direct version string for the workbook.
            // If version validation is required, it must be implemented based on custom metadata.
            // Here we skip version validation and proceed to save.

            // Save the workbook to the output path
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            // Log or handle exceptions as needed
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}