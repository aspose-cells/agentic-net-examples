using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace ReplaceGetPivotData
{
    class Program
    {
        /// <summary>
        /// Entry point. Replaces all occurrences of the deprecated GETPIVOTDATA function
        /// with a modern structured reference equivalent.
        /// </summary>
        /// <param name="args">
        /// args[0] - path to the source workbook (e.g., "input.xlsx").
        /// args[1] - optional path for the output workbook (e.g., "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ReplaceGetPivotData <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(
                Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                Path.GetFileNameWithoutExtension(inputPath) + "_updated.xlsx");

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");

                // Regular expression to capture GETPIVOTDATA arguments.
                // Example formula: =GETPIVOTDATA("Sum of Amount","PivotTable1")
                // This regex captures the data field and the pivot table name.
                Regex getPivotDataRegex = new Regex(
                    @"GETPIVOTDATA\s*\(\s*""(?<dataField>[^""]+)""\s*,\s*""(?<pivotName>[^""]+)""",
                    RegexOptions.IgnoreCase | RegexOptions.Compiled);

                int replaceCount = 0;

                // Iterate through all worksheets and cells
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (cell.IsFormula && !string.IsNullOrEmpty(cell.Formula))
                        {
                            string formula = cell.Formula;
                            Match match = getPivotDataRegex.Match(formula);
                            if (match.Success)
                            {
                                string dataField = match.Groups["dataField"].Value;
                                string pivotName = match.Groups["pivotName"].Value;

                                // Build a structured reference formula.
                                // Structured reference syntax: =SUM(PivotTableName[DataField])
                                // If the original formula contains additional field/item pairs,
                                // they are ignored in this simple conversion (advanced parsing can be added).
                                string structuredFormula = $"=SUM({pivotName}[{dataField}])";

                                // Preserve any leading "=" that Aspose.Cells expects.
                                cell.Formula = structuredFormula;
                                replaceCount++;

                                Console.WriteLine(
                                    $"Replaced GETPIVOTDATA in sheet \"{sheet.Name}\" cell {cell.Name}:");
                                Console.WriteLine($"    Old: {formula}");
                                Console.WriteLine($"    New: {structuredFormula}");
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Replacement complete. {replaceCount} formula(s) updated.");
                Console.WriteLine($"Saved updated workbook to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}