using System;
using System.IO;
using Aspose.Cells;

namespace SetWorksheetsToNormalView
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable's directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "input.xlsx");
                outputPath = Path.Combine(exeDir, "output_normal_view.xlsx");
                Console.WriteLine("Usage: SetWorksheetsToNormalView <input.xlsx> <output.xlsx>");
                Console.WriteLine($"No arguments supplied, using default files:\n  Input : {inputPath}\n  Output: {outputPath}");
            }

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.Error.WriteLine("Failed to create output directory:");
                Console.Error.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets and set normal view mode
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Ensure the worksheet is not in Page Break Preview
                    sheet.IsPageBreakPreview = false;

                    // Set the view type to Normal (use NormalView enum value)
                    sheet.ViewType = ViewType.NormalView;

                    // Optional: reset zoom to 100% for consistency
                    sheet.Zoom = 100;
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully saved workbook with normal view mode to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}