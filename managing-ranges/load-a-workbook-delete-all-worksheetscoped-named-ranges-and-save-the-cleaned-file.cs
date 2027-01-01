using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If arguments are provided, use them; otherwise fall back to default names.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output_cleaned.xlsx";

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Error: Input file \"{inputPath}\" not found.");
            Environment.Exit(1);
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Workbook loaded from \"{inputPath}\".");

            // Get the collection of all defined names (both workbook‑ and worksheet‑scoped).
            NameCollection allNames = workbook.Worksheets.Names;

            // Remove worksheet‑scoped names. Worksheet‑scoped names contain a sheet name followed by '!' (e.g., Sheet1!MyRange).
            for (int i = allNames.Count - 1; i >= 0; i--)
            {
                Name name = allNames[i];
                if (name.Text != null && name.Text.Contains("!"))
                {
                    allNames.RemoveAt(i);
                    Console.WriteLine($"Removed worksheet‑scoped named range \"{name.Text}\".");
                }
            }

            // Save the cleaned workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Cleaned workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Environment.Exit(1);
        }
    }
}