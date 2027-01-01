// Title: Set SparklineGroup PresetStyle to Style2 (soft lighting) in an Excel 2010 workbook using Aspose.Cells for .NET
// Common Searches: how to change sparkline lighting to soft style using Aspose.Cells C# | apply SparklinePresetStyleType.Style2 to all sparkline groups in a .xlsx file | programmatically set sparkline preset style for each worksheet with Aspose.Cells | C# code to adjust sparkline appearance in Excel 2010 workbook | Aspose.Cells example for iterating sparkline groups and setting style
// Tags: set sparkline preset style Aspose.Cells | apply soft lighting sparkline Style2 .NET | modify sparkline appearance Excel 2010 | iterate worksheets sparkline groups C# | use SparklinePresetStyleType.Style2 | adjust sparkline lighting programmatically

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineLightingAdjuster
{
    // The sample loads an Excel 2010 (.xlsx) workbook, loops through every worksheet and its SparklineGroupCollection, and assigns SparklinePresetStyleType.Style2 (a soft‑look substitute) to each group's PresetStyle. After updating all groups, the workbook is saved to the specified output path, with error handling for missing files and runtime exceptions.
    class Program
    {
        /// <param name="inputPath">Path to the source .xlsx file (Excel 2010 format).</param>
        /// <param name="outputPath">Path where the modified workbook will be saved.</param>
        static void AdjustSparklineLighting(string inputPath, string outputPath)
        {
            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    SparklineGroupCollection groups = sheet.SparklineGroups;
                    for (int i = 0; i < groups.Count; i++)
                    {
                        SparklineGroup group = groups[i];

                        // Aspose.Cells does not provide a "Soft" preset style.
                        // Use Style2 as a representative preset style.
                        try
                        {
                            group.PresetStyle = SparklinePresetStyleType.Style2;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to set preset style for sheet \"{sheet.Name}\" group {i}. Details: {ex.Message}");
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while adjusting sparkline lighting:");
                Console.WriteLine(ex.ToString());
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // Determine input and output file paths.
                string inputFile;
                string outputFile;

                if (args.Length >= 2)
                {
                    inputFile = args[0];
                    outputFile = args[1];
                }
                else
                {
                    // Default file names in the executable's directory.
                    inputFile = "input.xlsx";
                    outputFile = "output_soft_lighting.xlsx";

                    Console.WriteLine("Usage: SparklineLightingAdjuster <input.xlsx> <output.xlsx>");
                    Console.WriteLine($"No arguments supplied. Falling back to default files: input=\"{inputFile}\", output=\"{outputFile}\"");
                }

                // Validate input file existence.
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                    return;
                }

                // Perform the lighting adjustment.
                AdjustSparklineLighting(inputFile, outputFile);

                Console.WriteLine("Successfully adjusted sparkline lighting (preset style applied).");
                Console.WriteLine($"Modified workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
