using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If no arguments are supplied, a new workbook will be created.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output_landscape.xlsx";

        Workbook workbook = null;

        try
        {
            // Load an existing workbook if the file exists; otherwise create a new one.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Input file not found. Created a new workbook.");
            }

            // Ensure there is at least one worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // Set the page orientation of the worksheet to Landscape.
            sheet.PageSetup.Orientation = PageOrientationType.Landscape;
            Console.WriteLine($"Worksheet \"{sheet.Name}\" orientation set to Landscape.");

            // Optional: add a note to demonstrate that the workbook was modified.
            sheet.Cells["A1"].PutValue("Page orientation set to Landscape.");

            // Save the workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
        finally
        {
            // Clean up resources.
            workbook?.Dispose();
        }
    }
}