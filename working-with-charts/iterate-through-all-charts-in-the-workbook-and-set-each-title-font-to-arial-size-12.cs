using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If not supplied via command‑line arguments, use default names in the executable's folder.
        string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
        string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

        // Verify that the input workbook exists.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at \"{inputPath}\".");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Iterate through every worksheet.
            foreach (Worksheet worksheet in workbook.Worksheets)
            {
                // Iterate through every chart on the worksheet.
                foreach (Chart chart in worksheet.Charts)
                {
                    // Ensure the title is visible; otherwise font changes are not rendered.
                    chart.Title.IsVisible = true;

                    // Set the title font to Arial, size 12.
                    chart.Title.Font.Name = "Arial";
                    chart.Title.Font.Size = 12;

                    // Optionally, you can also set the font color or other properties here.
                    // Example: chart.Title.Font.Color = Color.Black;
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Success: Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any exception details; do not hide failures.
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}