using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If only one argument is supplied, the workbook will be overwritten.
        // If two arguments are supplied, the first is the source file and the second is the destination file.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : inputPath;

        // Validate that the source file exists.
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Iterate through all worksheets in the workbook.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Hide worksheets whose names start with "Temp" (case‑insensitive).
                if (!string.IsNullOrEmpty(sheet.Name) &&
                    sheet.Name.StartsWith("Temp", StringComparison.OrdinalIgnoreCase))
                {
                    sheet.IsVisible = false;
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" has been hidden.");
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.Error.WriteLine("An exception occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}