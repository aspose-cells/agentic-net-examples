using System;
using System.IO;
using Aspose.Cells;

namespace RenameActiveWorksheet
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1)
            {
                inputPath = args[0];
                outputPath = args.Length >= 2 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "Renamed_" + Path.GetFileName(inputPath));
            }
            else
            {
                // Default file names if none are provided
                inputPath = "input.xlsx";
                outputPath = "Renamed_input.xlsx";
                Console.WriteLine("No command‑line arguments supplied. Using default input file \"input.xlsx\" and output file \"Renamed_input.xlsx\".");
            }

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Get the active sheet index (zero‑based)
                int activeIndex = workbook.Worksheets.ActiveSheetIndex;

                // Ensure the index is within range
                if (activeIndex < 0 || activeIndex >= workbook.Worksheets.Count)
                {
                    Console.Error.WriteLine("Error: Active sheet index is out of range.");
                    return;
                }

                // Access the active worksheet
                Worksheet activeSheet = workbook.Worksheets[activeIndex];

                // Rename the worksheet while preserving all cell data
                string newName = "QuarterlyReport";

                // Check for name conflict
                bool nameExists = false;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Name.Equals(newName, StringComparison.OrdinalIgnoreCase))
                    {
                        nameExists = true;
                        break;
                    }
                }

                if (nameExists)
                {
                    Console.Error.WriteLine($"Error: A worksheet with the name \"{newName}\" already exists in the workbook.");
                    return;
                }

                activeSheet.Name = newName;
                Console.WriteLine($"Active worksheet (index {activeIndex}) renamed to \"{newName}\".");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}