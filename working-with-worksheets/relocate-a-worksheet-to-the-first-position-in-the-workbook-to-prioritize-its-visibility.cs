using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetRelocator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
                outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(),
                                          Path.GetFileNameWithoutExtension(inputPath) + "_Relocated.xlsx");
            }
            else
            {
                // No arguments supplied – create a sample workbook in memory
                inputPath = null;
                outputPath = "SampleWorkbook_Relocated.xlsx";
            }

            try
            {
                Workbook workbook;

                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file provided. Creating a sample workbook with three sheets.");
                    workbook = new Workbook(); // creates a default sheet named "Sheet1"
                    workbook.Worksheets.Add("Sheet2");
                    workbook.Worksheets.Add("Sheet3");

                    // Populate each sheet with a simple identifier so we can see the order after relocation
                    for (int i = 0; i < workbook.Worksheets.Count; i++)
                    {
                        Worksheet ws = workbook.Worksheets[i];
                        ws.Cells["A1"].PutValue($"This is {ws.Name}");
                    }
                }

                // Choose the worksheet to move.
                // For demonstration we move the last worksheet to the first position.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("The workbook contains no worksheets. Exiting.");
                    return;
                }

                Worksheet sheetToMove = workbook.Worksheets[workbook.Worksheets.Count - 1];
                Console.WriteLine($"Moving worksheet \"{sheetToMove.Name}\" (index {sheetToMove.Index}) to position 0...");

                // Relocate the worksheet to the first position (index 0)
                sheetToMove.MoveTo(0);

                // Verify the new order
                Console.WriteLine("Current worksheet order after relocation:");
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Console.WriteLine($"  Index {i}: {workbook.Worksheets[i].Name}");
                }

                // Save the modified workbook
                Console.WriteLine($"Saving relocated workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Save completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}