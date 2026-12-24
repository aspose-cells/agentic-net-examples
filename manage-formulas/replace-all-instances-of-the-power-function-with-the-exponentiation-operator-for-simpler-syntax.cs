using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsPowerFunctionReplacer
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage: AsposeCellsPowerFunctionReplacer.exe [inputFilePath] [outputFilePath]
        /// If no arguments are supplied, defaults to "input.xlsx" and "output.xlsx" in the executable's directory.
        /// </summary>
        static void Main(string[] args)
        {
            // Resolve input and output file paths
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at \"{inputPath}\"");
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
                Console.WriteLine("Failed to create output directory:");
                Console.WriteLine(dirEx.Message);
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Regular expression to match POWER function calls.
                // Captures two arguments, allowing whitespace and nested parentheses.
                // Example: POWER(A1,2) -> (A1)^(2)
                // Supports multiple POWER calls in a single formula.
                Regex powerRegex = new Regex(
                    @"POWER\s*\(\s*(?<arg1>(?:[^,()]|\((?<Depth>)|\)(?<-Depth>))+(?(Depth)(?!)))\s*,\s*(?<arg2>(?:[^)()]|\((?<Depth2>)|\)(?<-Depth2>))+(?(Depth2)(?!)))\s*\)",
                    RegexOptions.IgnoreCase | RegexOptions.Compiled);

                int totalReplacements = 0;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all cells that contain formulas
                    foreach (Cell cell in sheet.Cells)
                    {
                        // Use IsFormula to determine if the cell holds a formula
                        if (!cell.IsFormula) continue;

                        string originalFormula = cell.Formula;
                        string transformedFormula = originalFormula;

                        // Perform replacement while POWER exists in the formula
                        // Using a loop to handle nested or multiple occurrences after each replacement
                        while (true)
                        {
                            Match match = powerRegex.Match(transformedFormula);
                            if (!match.Success) break;

                            string arg1 = match.Groups["arg1"].Value.Trim();
                            string arg2 = match.Groups["arg2"].Value.Trim();

                            // Build the replacement string
                            string replacement = $"({arg1})^({arg2})";

                            // Replace only the first occurrence to avoid overlapping issues
                            transformedFormula = powerRegex.Replace(transformedFormula, replacement, 1);
                            totalReplacements++;
                        }

                        // If any changes were made, update the cell formula
                        if (!originalFormula.Equals(transformedFormula, StringComparison.Ordinal))
                        {
                            cell.Formula = transformedFormula;
                            Console.WriteLine($"Updated cell {cell.Name} on sheet \"{sheet.Name}\":");
                            Console.WriteLine($"  Old: {originalFormula}");
                            Console.WriteLine($"  New: {transformedFormula}");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                Console.WriteLine($"Total POWER function replacements performed: {totalReplacements}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}