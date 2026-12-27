using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetVisibilityToggle
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are provided, use them; otherwise fall back to default names in the executable directory.
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && File.Exists(args[0]))
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "output.xlsx");
            }
            else
            {
                // Default files (ensure they exist in the working directory).
                inputPath = "input.xlsx";
                outputPath = "output.xlsx";

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" not found. Place an Excel file with this name in the working directory or specify a path as the first argument.");
                    return;
                }
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                Console.WriteLine($"Workbook loaded. Contains {workbook.Worksheets.Count} worksheet(s).");

                // Iterate through each worksheet and toggle its visibility based on a simple condition.
                // Example condition: if the worksheet name contains the word "Hide", make it hidden; otherwise ensure it is visible.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Current visibility state.
                    VisibilityType current = sheet.VisibilityType;

                    // Determine desired visibility.
                    VisibilityType desired;
                    if (sheet.Name.IndexOf("Hide", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        desired = VisibilityType.Hidden;
                    }
                    else
                    {
                        desired = VisibilityType.Visible;
                    }

                    // Apply the change only if it differs from the current state.
                    if (current != desired)
                    {
                        sheet.VisibilityType = desired;
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" visibility changed from {current} to {desired}.");
                    }
                    else
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" already {current}.");
                    }
                }

                // Save the updated workbook to the output path.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}